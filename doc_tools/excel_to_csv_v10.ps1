Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Xml -ErrorAction SilentlyContinue
Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue
Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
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

$fastXlsxCs = @"
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using System.Xml;
using System.Linq;

public class FastSheetResult {
    public string SheetName;
    public int RowCount;
    public int Chars;
    public string Block;
}

public class FastWorkbookResult {
    public List<FastSheetResult> Sheets = new List<FastSheetResult>();
}

public class FastXlsxParser {
    private class SstEntry {
        public string Text;
        public bool HasRich;
        public string FontColor;
        public string Strike;
    }

    private class FontInfo {
        public string Name;
        public string Size;
        public string Bold;
        public string Italic;
        public string Strike;
        public string ColorText;
    }

    private class StyleInfo {
        public string NumFormat;
        public bool IsDate;
        public string FontColor;
        public string BgColor;
        public string FontName;
        public string FontSize;
        public string Bold;
        public string Italic;
        public string Strike;
        public string HAlign;
        public string VAlign;
        public string Wrap;
    }

    private class DxfStyleInfo {
        public string FontColor;
        public string BgColor;
        public string Bold;
        public string Italic;
        public string Strike;
        public string NumFormat;
    }

    private class ColMeta {
        public string Width;
        public string Visible;
    }

    private class MergeRect {
        public int R1, C1, R2, C2;
        public string Addr;
    }

    private class CellItem {
        public int RowIndex;
        public int ColIndex;
        public string Address;
        public string Disp;
        public string Formula;
        public StyleInfo Style;
        public bool IsRich;
        public string RichColor;
        public string RichStrike;
        public string Validation;
    }

    private class RowData {
        public int RowNum;
        public string Height;
        public string Visible;
        public int LastNonEmptyCol;
        public List<CellItem> Cells = new List<CellItem>();
    }

    private class ValidationRule {
        public string Sqref;
        public string Label;
    }

    private static readonly Regex CleanFmtLiteralRx = new Regex("\"[^\"]*\"", RegexOptions.Compiled);
    private static readonly Regex CleanFmtBracketRx = new Regex("\\[[^\\]]*\\]", RegexOptions.Compiled);
    private static readonly Regex CleanFmtEscRx = new Regex("\\\\.", RegexOptions.Compiled);
    private static readonly Regex DateCharRx = new Regex("[yMdHhSs]", RegexOptions.Compiled);
    private static readonly Regex NumFmtRx = new Regex("#|0\\.0", RegexOptions.Compiled);

    private static string ColIndexToLetter(int colIndex) {
        if (colIndex <= 0) return "";
        char[] buf = new char[8];
        int pos = 8;
        int n = colIndex;
        while (n > 0) {
            int rem = (n - 1) % 26;
            buf[--pos] = (char)(65 + rem);
            n = (n - 1 - rem) / 26;
        }
        return new string(buf, pos, 8 - pos);
    }

    private static void ParseCellRef(string cellRef, out int colIdx, out int rowIdx) {
        colIdx = 0;
        rowIdx = 0;
        if (string.IsNullOrEmpty(cellRef)) return;
        for (int i = 0; i < cellRef.Length; i++) {
            char ch = cellRef[i];
            if (ch >= 'A' && ch <= 'Z') {
                colIdx = colIdx * 26 + (ch - 64);
            } else if (ch >= 'a' && ch <= 'z') {
                colIdx = colIdx * 26 + (ch - 96);
            } else if (ch >= '0' && ch <= '9') {
                rowIdx = rowIdx * 10 + (ch - '0');
            }
        }
    }

    private static bool ParseRangeToken(string token, out int r1, out int c1, out int r2, out int c2) {
        r1 = 0; c1 = 0; r2 = 0; c2 = 0;
        if (string.IsNullOrWhiteSpace(token)) return false;
        string t = token.Trim().Replace("$", "");
        int bang = t.IndexOf('!');
        if (bang >= 0) t = t.Substring(bang + 1);
        int colon = t.IndexOf(':');
        if (colon < 0) {
            ParseCellRef(t, out c1, out r1);
            if (c1 <= 0 || r1 <= 0) return false;
            c2 = c1;
            r2 = r1;
            return true;
        }
        string p1 = t.Substring(0, colon);
        string p2 = t.Substring(colon + 1);
        ParseCellRef(p1, out c1, out r1);
        ParseCellRef(p2, out c2, out r2);
        // 列全体 (例: A:C)
        if (r1 == 0 && r2 == 0 && c1 > 0 && c2 > 0) {
            r1 = 1;
            r2 = 1048576;
        }
        // 行全体 (例: 1:10)
        else if (c1 == 0 && c2 == 0 && r1 > 0 && r2 > 0) {
            c1 = 1;
            c2 = 16384;
        }
        if (c1 <= 0 || r1 <= 0 || c2 <= 0 || r2 <= 0) return false;
        if (r1 > r2) { int tmp = r1; r1 = r2; r2 = tmp; }
        if (c1 > c2) { int tmp = c1; c1 = c2; c2 = tmp; }
        return true;
    }

    private static long MakeCellKey(int row, int col) {
        return ((long)row << 20) | (uint)col;
    }

    private static string GetIndexedColorHex(int index) {
        switch (index) {
            case 0: return "#000000";
            case 1: return "#FFFFFF";
            case 2: return "#FF0000";
            case 3: return "#00FF00";
            case 4: return "#0000FF";
            case 5: return "#FFFF00";
            case 6: return "#FF00FF";
            case 7: return "#00FFFF";
            case 8: return "#000000";
            case 9: return "#FFFFFF";
            case 10: return "#FF0000";
            case 11: return "#00FF00";
            case 12: return "#0000FF";
            case 13: return "#FFFF00";
            case 14: return "#FF00FF";
            case 15: return "#00FFFF";
            case 16: return "#800000";
            case 17: return "#008000";
            case 18: return "#000080";
            case 19: return "#808000";
            case 20: return "#800080";
            case 21: return "#008080";
            case 22: return "#C0C0C0";
            case 23: return "#808080";
            default: return null;
        }
    }

    private static string ApplyTint(string hex, double tint) {
        if (string.IsNullOrEmpty(hex) || hex.Length != 7 || tint == 0.0) return hex;
        int r = Convert.ToInt32(hex.Substring(1, 2), 16);
        int g = Convert.ToInt32(hex.Substring(3, 2), 16);
        int b = Convert.ToInt32(hex.Substring(5, 2), 16);
        if (tint < 0) {
            double f = 1.0 + tint;
            r = (int)Math.Round(r * f);
            g = (int)Math.Round(g * f);
            b = (int)Math.Round(b * f);
        } else {
            r = (int)Math.Round(r * (1.0 - tint) + 255.0 * tint);
            g = (int)Math.Round(g * (1.0 - tint) + 255.0 * tint);
            b = (int)Math.Round(b * (1.0 - tint) + 255.0 * tint);
        }
        if (r < 0) r = 0; else if (r > 255) r = 255;
        if (g < 0) g = 0; else if (g > 255) g = 255;
        if (b < 0) b = 0; else if (b > 255) b = 255;
        return string.Format("#{0:X2}{1:X2}{2:X2}", r, g, b);
    }

    private static string FormatColorLabel(string hex) {
        if (string.IsNullOrEmpty(hex)) return "-";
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

    private static string ResolveColorFromReader(XmlReader xr, string[] themeColors) {
        string rgb = xr.GetAttribute("rgb");
        string hex = null;
        if (!string.IsNullOrEmpty(rgb)) {
            if (rgb.Length == 8) hex = "#" + rgb.Substring(2, 6).ToUpperInvariant();
            else if (rgb.Length == 6) hex = "#" + rgb.ToUpperInvariant();
        } else {
            string themeAttr = xr.GetAttribute("theme");
            if (!string.IsNullOrEmpty(themeAttr)) {
                int tIdx;
                if (int.TryParse(themeAttr, out tIdx) && themeColors != null && tIdx >= 0 && tIdx < themeColors.Length) {
                    hex = themeColors[tIdx];
                }
            } else {
                string idxAttr = xr.GetAttribute("indexed");
                if (!string.IsNullOrEmpty(idxAttr)) {
                    int idx;
                    if (int.TryParse(idxAttr, out idx)) hex = GetIndexedColorHex(idx);
                }
            }
        }
        if (hex != null) {
            string tintAttr = xr.GetAttribute("tint");
            if (!string.IsNullOrEmpty(tintAttr)) {
                double tintVal;
                if (double.TryParse(tintAttr, NumberStyles.Float, CultureInfo.InvariantCulture, out tintVal)) {
                    hex = ApplyTint(hex, tintVal);
                }
            }
        }
        return hex;
    }

    private static string ResolveColorFromNode(XmlElement node, string[] themeColors) {
        if (node == null) return null;
        string rgb = node.GetAttribute("rgb");
        string hex = null;
        if (!string.IsNullOrEmpty(rgb)) {
            if (rgb.Length == 8) hex = "#" + rgb.Substring(2, 6).ToUpperInvariant();
            else if (rgb.Length == 6) hex = "#" + rgb.ToUpperInvariant();
        } else {
            string themeAttr = node.GetAttribute("theme");
            if (!string.IsNullOrEmpty(themeAttr)) {
                int tIdx;
                if (int.TryParse(themeAttr, out tIdx) && themeColors != null && tIdx >= 0 && tIdx < themeColors.Length) {
                    hex = themeColors[tIdx];
                }
            } else {
                string idxAttr = node.GetAttribute("indexed");
                if (!string.IsNullOrEmpty(idxAttr)) {
                    int idx;
                    if (int.TryParse(idxAttr, out idx)) hex = GetIndexedColorHex(idx);
                }
            }
        }
        if (hex != null) {
            string tintAttr = node.GetAttribute("tint");
            if (!string.IsNullOrEmpty(tintAttr)) {
                double tintVal;
                if (double.TryParse(tintAttr, NumberStyles.Float, CultureInfo.InvariantCulture, out tintVal)) {
                    hex = ApplyTint(hex, tintVal);
                }
            }
        }
        return hex;
    }

    private static string GetBuiltInNumFmtCode(int id) {
        switch (id) {
            case 0: return "General";
            case 1: return "0";
            case 2: return "0.00";
            case 3: return "#,##0";
            case 4: return "#,##0.00";
            case 9: return "0%";
            case 10: return "0.00%";
            case 11: return "0.00E+00";
            case 14: return "yyyy/m/d";
            case 15: return "d-mmm-yy";
            case 16: return "d-mmm";
            case 17: return "mmm-yy";
            case 18: return "h:mm AM/PM";
            case 19: return "h:mm:ss AM/PM";
            case 20: return "h:mm";
            case 21: return "h:mm:ss";
            case 22: return "yyyy/m/d h:mm";
            case 27: return "[$-411]ge.m.d";
            case 30: return "m/d/yy";
            case 31: return "yyyy\"年\"m\"月\"d\"日\"";
            case 49: return "@";
            default: return "";
        }
    }

    private static bool IsDateNumFmt(int numFmtId, string formatCode) {
        if ((numFmtId >= 14 && numFmtId <= 22) || (numFmtId >= 27 && numFmtId <= 36) || (numFmtId >= 45 && numFmtId <= 47)) {
            return true;
        }
        if (string.IsNullOrEmpty(formatCode) || formatCode == "General" || formatCode == "@") return false;
        string clean = CleanFmtLiteralRx.Replace(formatCode, "");
        clean = CleanFmtBracketRx.Replace(clean, "");
        clean = CleanFmtEscRx.Replace(clean, "");
        return DateCharRx.IsMatch(clean) && !NumFmtRx.IsMatch(clean);
    }

    private static string GetAlignLabel(string val, string axis) {
        if (string.IsNullOrEmpty(val)) return "-";
        if (axis == "H") {
            switch (val) {
                case "general": return "標準";
                case "left": return "左詰め";
                case "center": return "中央揃え";
                case "right": return "右詰め";
                case "justify": return "両端揃え";
                case "distributed": return "均等割り付け";
                case "fill": return "繰り返し";
                case "centerContinuous": return "選択範囲内で中央";
                default: return val;
            }
        } else {
            switch (val) {
                case "top": return "上詰め";
                case "center": return "中央揃え";
                case "bottom": return "下詰め";
                case "justify": return "両端揃え";
                case "distributed": return "均等割り付け";
                default: return val;
            }
        }
    }

    private static string GetValidationTypeLabel(string vType) {
        switch (vType) {
            case "list": return "リスト";
            case "whole": return "整数";
            case "decimal": return "小数点数";
            case "date": return "日付";
            case "time": return "時刻";
            case "textLength": return "文字列の長さ";
            case "custom": return "ユーザー設定";
            case "none":
            case "":
            case null: return "すべての値";
            default: return vType;
        }
    }

    private static string GetOperatorLabel(string op) {
        if (string.IsNullOrEmpty(op)) return "between";
        switch (op) {
            case "between": return "次の値の間";
            case "notBetween": return "次の値の間以外";
            case "equal": return "次の値に等しい";
            case "notEqual": return "次の値に等しくない";
            case "lessThan": return "次の値より小さい";
            case "lessOrEqual": return "次の値以下";
            case "greaterThan": return "次の値より大きい";
            case "greaterOrEqual": return "次の値以上";
            default: return op;
        }
    }

    private static string FormatValidationLabel(string vType, string op, string f1, string f2) {
        string tLabel = GetValidationTypeLabel(vType);
        if (vType == "list") {
            if (string.IsNullOrEmpty(f1)) return tLabel;
            string trimF1 = f1.Trim();
            if (trimF1.StartsWith("\"") && trimF1.EndsWith("\"") && trimF1.Length >= 2) {
                return tLabel + ": " + trimF1.Substring(1, trimF1.Length - 2);
            }
            if (!trimF1.StartsWith("=")) trimF1 = "=" + trimF1;
            return tLabel + ": " + trimF1;
        }
        if (vType == "custom") {
            if (string.IsNullOrEmpty(f1)) return tLabel;
            string cf = f1.StartsWith("=") ? f1 : ("=" + f1);
            return tLabel + ": " + cf;
        }
        if (string.IsNullOrEmpty(f1) && string.IsNullOrEmpty(f2)) return tLabel;
        string opLabel = GetOperatorLabel(op);
        if (!string.IsNullOrEmpty(f2)) {
            return tLabel + " (" + opLabel + "): " + f1 + " ～ " + f2;
        }
        return tLabel + " (" + opLabel + "): " + f1;
    }

    private static string GetCfTypeLabel(string cfType) {
        switch (cfType) {
            case "cellIs": return "セルの強調(値比較)";
            case "expression": return "数式を使用";
            case "colorScale": return "カラースケール";
            case "dataBar": return "データバー";
            case "iconSet": return "アイコンセット";
            case "top10": return "上位/下位";
            case "aboveAverage": return "平均より上/下";
            case "duplicateValues": return "重複する値";
            case "uniqueValues": return "一意の値";
            case "containsText": return "指定文字列を含む";
            case "notContainsText": return "指定文字列を含まない";
            case "beginsWith": return "指定文字列で始まる";
            case "endsWith": return "指定文字列で終わる";
            case "containsBlanks": return "空白";
            case "notContainsBlanks": return "空白以外";
            case "containsErrors": return "エラー";
            case "notContainsErrors": return "エラー以外";
            case "timePeriod": return "日付";
            default: return cfType ?? "";
        }
    }

    private static void AppendCsvField(StringBuilder sb, string text) {
        if (string.IsNullOrEmpty(text)) return;
        bool needQuote = false;
        for (int i = 0; i < text.Length; i++) {
            char ch = text[i];
            if (ch == ',' || ch == '"' || ch == '\r' || ch == '\n') {
                needQuote = true;
                break;
            }
        }
        if (!needQuote) {
            sb.Append(text);
            return;
        }
        sb.Append('"');
        for (int i = 0; i < text.Length; i++) {
            char ch = text[i];
            if (ch == '"') sb.Append("\"\"");
            else sb.Append(ch);
        }
        sb.Append('"');
    }

    private static void AppendExtraRuleRow(
        StringBuilder sb,
        string ruleKind,
        string nameOrPriority,
        string targetRange,
        string conditionOrRef,
        string formatOrNote
    ) {
        AppendCsvField(sb, ruleKind); sb.Append(',');
        AppendCsvField(sb, nameOrPriority); sb.Append(',');
        AppendCsvField(sb, targetRange); sb.Append(',');
        AppendCsvField(sb, conditionOrRef); sb.Append(',');
        AppendCsvField(sb, formatOrNote); sb.Append("\r\n");
    }

    private static ZipArchiveEntry FindEntry(ZipArchive zip, string path) {
        string norm = path.TrimStart('/');
        ZipArchiveEntry entry = zip.GetEntry(norm);
        if (entry != null) return entry;
        foreach (ZipArchiveEntry e in zip.Entries) {
            if (string.Equals(e.FullName, norm, StringComparison.OrdinalIgnoreCase)) return e;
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

    public static FastWorkbookResult ParseWorkbook(
        string filePath,
        string relPath,
        bool skipHiddenSheet,
        bool skipHiddenRow,
        int fileIdx,
        int totalFiles,
        string fileName,
        Label statusLabel
    ) {
        FastWorkbookResult wbResult = new FastWorkbookResult();

        using (FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
        using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read)) {
            // 1. テーマカラー取得
            string[] themeColors = new string[] {
                "#FFFFFF", "#000000", "#EEECE1", "#1F497D", "#4F81BD", "#C0504D",
                "#9BBB59", "#8064A2", "#4BACC6", "#F79646", "#0000FF", "#800080"
            };
            XmlDocument themeDoc = ReadZipXml(zip, "xl/theme/theme1.xml");
            if (themeDoc != null) {
                XmlNamespaceManager nsmT = new XmlNamespaceManager(themeDoc.NameTable);
                nsmT.AddNamespace("a", "http://schemas.openxmlformats.org/drawingml/2006/main");
                XmlNode clrScheme = themeDoc.SelectSingleNode("//a:clrScheme", nsmT);
                if (clrScheme != null) {
                    string[] tagOrder = new string[] {
                        "lt1", "dk1", "lt2", "dk2", "accent1", "accent2",
                        "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"
                    };
                    for (int ti = 0; ti < tagOrder.Length; ti++) {
                        XmlNode node = clrScheme.SelectSingleNode("a:" + tagOrder[ti], nsmT);
                        if (node != null) {
                            XmlElement srgb = node.SelectSingleNode("a:srgbClr", nsmT) as XmlElement;
                            if (srgb != null) {
                                themeColors[ti] = "#" + srgb.GetAttribute("val").ToUpperInvariant();
                            } else {
                                XmlElement sys = node.SelectSingleNode("a:sysClr", nsmT) as XmlElement;
                                if (sys != null && sys.HasAttribute("lastClr")) {
                                    themeColors[ti] = "#" + sys.GetAttribute("lastClr").ToUpperInvariant();
                                }
                            }
                        }
                    }
                }
            }

            // 2. 共有文字列 (xl/sharedStrings.xml)
            List<SstEntry> sstList = new List<SstEntry>(4096);
            ZipArchiveEntry sstEntry = FindEntry(zip, "xl/sharedStrings.xml");
            if (sstEntry != null) {
                using (Stream sstStream = sstEntry.Open()) {
                    XmlReaderSettings rs = new XmlReaderSettings();
                    rs.IgnoreWhitespace = false;
                    using (XmlReader xr = XmlReader.Create(sstStream, rs)) {
                        bool inSi = false;
                        bool hasRich = false;
                        bool inRPr = false;
                        bool inRPh = false;
                        bool inT = false;
                        bool hasStrikeTrue = false;
                        bool hasStrikeFalse = false;
                        bool curRunHasStrike = false;
                        StringBuilder sbPlain = new StringBuilder(256);
                        List<string> colorSet = new List<string>(4);

                        while (xr.Read()) {
                            XmlNodeType nt = xr.NodeType;
                            if (nt == XmlNodeType.Element) {
                                string ln = xr.LocalName;
                                if (ln == "si") {
                                    inSi = !xr.IsEmptyElement;
                                    hasRich = false;
                                    inRPr = false;
                                    inRPh = false;
                                    inT = false;
                                    hasStrikeTrue = false;
                                    hasStrikeFalse = false;
                                    sbPlain.Length = 0;
                                    colorSet.Clear();
                                    if (!inSi) {
                                        SstEntry emptySe = new SstEntry();
                                        emptySe.Text = "";
                                        emptySe.HasRich = false;
                                        sstList.Add(emptySe);
                                    }
                                } else if (inSi) {
                                    if (ln == "rPh") {
                                        if (!xr.IsEmptyElement) inRPh = true;
                                    } else if (!inRPh) {
                                        if (ln == "r") {
                                            hasRich = true;
                                            curRunHasStrike = false;
                                        } else if (ln == "rPr") {
                                            if (!xr.IsEmptyElement) inRPr = true;
                                        } else if (inRPr) {
                                            if (ln == "strike") {
                                                string sv = xr.GetAttribute("val");
                                                if (sv != "0" && sv != "false") curRunHasStrike = true;
                                            } else if (ln == "color") {
                                                string ch = ResolveColorFromReader(xr, themeColors);
                                                if (ch != null && !colorSet.Contains(ch)) colorSet.Add(ch);
                                            }
                                        } else if (ln == "t") {
                                            if (hasRich) {
                                                if (curRunHasStrike) hasStrikeTrue = true; else hasStrikeFalse = true;
                                            }
                                            if (!xr.IsEmptyElement) inT = true;
                                        }
                                    }
                                }
                            } else if (inT && (nt == XmlNodeType.Text || nt == XmlNodeType.CDATA || nt == XmlNodeType.SignificantWhitespace || nt == XmlNodeType.Whitespace)) {
                                sbPlain.Append(xr.Value);
                            } else if (nt == XmlNodeType.EndElement && inSi) {
                                string ln = xr.LocalName;
                                if (ln == "t") {
                                    inT = false;
                                } else if (ln == "rPh") {
                                    inRPh = false;
                                } else if (ln == "rPr") {
                                    inRPr = false;
                                } else if (ln == "si") {
                                    SstEntry se = new SstEntry();
                                    se.Text = sbPlain.ToString();
                                    se.HasRich = hasRich;
                                    if (hasRich) {
                                        if (hasStrikeTrue && hasStrikeFalse) se.Strike = "一部あり";
                                        else if (hasStrikeTrue) se.Strike = "あり";
                                        else se.Strike = "なし";
                                        if (colorSet.Count > 0) {
                                            StringBuilder csb = new StringBuilder();
                                            for (int ci = 0; ci < colorSet.Count; ci++) {
                                                if (ci > 0) csb.Append(", ");
                                                csb.Append(FormatColorLabel(colorSet[ci]));
                                            }
                                            se.FontColor = csb.ToString();
                                        }
                                    }
                                    sstList.Add(se);
                                    inSi = false;
                                }
                            }
                        }
                    }
                }
            }

            // 3. スタイル情報 (xl/styles.xml)
            Dictionary<int, string> customNumFmts = new Dictionary<int, string>();
            List<FontInfo> fontList = new List<FontInfo>();
            List<string> fillList = new List<string>();
            List<StyleInfo> cellXfCache = new List<StyleInfo>();
            List<DxfStyleInfo> dxfList = new List<DxfStyleInfo>();

            XmlDocument stylesDoc = ReadZipXml(zip, "xl/styles.xml");
            if (stylesDoc != null && stylesDoc.DocumentElement != null) {
                XmlElement rootSt = stylesDoc.DocumentElement;
                foreach (XmlElement nf in rootSt.SelectNodes("./*[local-name()='numFmts']/*[local-name()='numFmt']")) {
                    int nfId;
                    if (int.TryParse(nf.GetAttribute("numFmtId"), out nfId)) {
                        customNumFmts[nfId] = nf.GetAttribute("formatCode");
                    }
                }
                foreach (XmlElement fn in rootSt.SelectNodes("./*[local-name()='fonts']/*[local-name()='font']")) {
                    XmlElement nameNode = fn.SelectSingleNode("./*[local-name()='name']") as XmlElement;
                    XmlElement szNode   = fn.SelectSingleNode("./*[local-name()='sz']") as XmlElement;
                    XmlElement bNode    = fn.SelectSingleNode("./*[local-name()='b']") as XmlElement;
                    XmlElement iNode    = fn.SelectSingleNode("./*[local-name()='i']") as XmlElement;
                    XmlElement stNode   = fn.SelectSingleNode("./*[local-name()='strike']") as XmlElement;
                    XmlElement cNode    = fn.SelectSingleNode("./*[local-name()='color']") as XmlElement;
                    string fHex = ResolveColorFromNode(cNode, themeColors);
                    FontInfo fi = new FontInfo();
                    fi.Name = nameNode != null ? nameNode.GetAttribute("val") : "";
                    fi.Size = szNode != null ? szNode.GetAttribute("val") : "";
                    fi.Bold = (bNode != null && bNode.GetAttribute("val") != "0" && bNode.GetAttribute("val") != "false") ? "太字" : "-";
                    fi.Italic = (iNode != null && iNode.GetAttribute("val") != "0" && iNode.GetAttribute("val") != "false") ? "斜体" : "-";
                    fi.Strike = (stNode != null && stNode.GetAttribute("val") != "0" && stNode.GetAttribute("val") != "false") ? "あり" : "なし";
                    fi.ColorText = FormatColorLabel(fHex);
                    fontList.Add(fi);
                }
                foreach (XmlElement fl in rootSt.SelectNodes("./*[local-name()='fills']/*[local-name()='fill']")) {
                    XmlElement pf = fl.SelectSingleNode("./*[local-name()='patternFill']") as XmlElement;
                    string bgText = "-";
                    if (pf != null) {
                        string pt = pf.GetAttribute("patternType");
                        if (!string.IsNullOrEmpty(pt) && pt != "none") {
                            XmlElement fg = pf.SelectSingleNode("./*[local-name()='fgColor']") as XmlElement;
                            string bgHex = ResolveColorFromNode(fg, themeColors);
                            if (bgHex != null) bgText = FormatColorLabel(bgHex);
                        }
                    }
                    fillList.Add(bgText);
                }
                foreach (XmlElement xf in rootSt.SelectNodes("./*[local-name()='cellXfs']/*[local-name()='xf']")) {
                    int nfId = 0, fId = 0, flId = 0;
                    if (xf.HasAttribute("numFmtId")) int.TryParse(xf.GetAttribute("numFmtId"), out nfId);
                    if (xf.HasAttribute("fontId")) int.TryParse(xf.GetAttribute("fontId"), out fId);
                    if (xf.HasAttribute("fillId")) int.TryParse(xf.GetAttribute("fillId"), out flId);

                    string nfCode;
                    if (!customNumFmts.TryGetValue(nfId, out nfCode)) nfCode = GetBuiltInNumFmtCode(nfId);
                    if (string.IsNullOrEmpty(nfCode)) nfCode = "General";

                    FontInfo fi = (fId >= 0 && fId < fontList.Count) ? fontList[fId] : null;
                    string bgLabel = (flId >= 0 && flId < fillList.Count) ? fillList[flId] : "-";
                    XmlElement alNode = xf.SelectSingleNode("./*[local-name()='alignment']") as XmlElement;

                    StyleInfo si = new StyleInfo();
                    si.NumFormat = nfCode;
                    si.IsDate = IsDateNumFmt(nfId, nfCode);
                    si.FontColor = fi != null ? fi.ColorText : "-";
                    si.BgColor = bgLabel;
                    si.FontName = fi != null ? fi.Name : "";
                    si.FontSize = fi != null ? fi.Size : "";
                    si.Bold = fi != null ? fi.Bold : "-";
                    si.Italic = fi != null ? fi.Italic : "-";
                    si.Strike = fi != null ? fi.Strike : "なし";
                    si.HAlign = alNode != null ? GetAlignLabel(alNode.GetAttribute("horizontal"), "H") : "-";
                    si.VAlign = alNode != null ? GetAlignLabel(alNode.GetAttribute("vertical"), "V") : "-";
                    si.Wrap = (alNode != null && (alNode.GetAttribute("wrapText") == "1" || alNode.GetAttribute("wrapText") == "true")) ? "折り返し" : "-";
                    cellXfCache.Add(si);
                }

                // 条件付き書式用の差分書式 (dxfs)
                foreach (XmlElement dxf in rootSt.SelectNodes("./*[local-name()='dxfs']/*[local-name()='dxf']")) {
                    DxfStyleInfo ds = new DxfStyleInfo();
                    XmlElement fn = dxf.SelectSingleNode("./*[local-name()='font']") as XmlElement;
                    if (fn != null) {
                        XmlElement bNode  = fn.SelectSingleNode("./*[local-name()='b']") as XmlElement;
                        XmlElement iNode  = fn.SelectSingleNode("./*[local-name()='i']") as XmlElement;
                        XmlElement stNode = fn.SelectSingleNode("./*[local-name()='strike']") as XmlElement;
                        XmlElement cNode  = fn.SelectSingleNode("./*[local-name()='color']") as XmlElement;
                        if (bNode != null && bNode.GetAttribute("val") != "0" && bNode.GetAttribute("val") != "false") ds.Bold = "太字";
                        if (iNode != null && iNode.GetAttribute("val") != "0" && iNode.GetAttribute("val") != "false") ds.Italic = "斜体";
                        if (stNode != null && stNode.GetAttribute("val") != "0" && stNode.GetAttribute("val") != "false") ds.Strike = "あり";
                        string fHex = ResolveColorFromNode(cNode, themeColors);
                        if (fHex != null) ds.FontColor = FormatColorLabel(fHex);
                    }
                    XmlElement fl = dxf.SelectSingleNode("./*[local-name()='fill']/*[local-name()='patternFill']") as XmlElement;
                    if (fl != null) {
                        XmlElement bgNode = fl.SelectSingleNode("./*[local-name()='bgColor']") as XmlElement;
                        XmlElement fgNode = fl.SelectSingleNode("./*[local-name()='fgColor']") as XmlElement;
                        string bgHex = ResolveColorFromNode(bgNode, themeColors);
                        if (bgHex == null) bgHex = ResolveColorFromNode(fgNode, themeColors);
                        if (bgHex != null) ds.BgColor = FormatColorLabel(bgHex);
                    }
                    XmlElement nf = dxf.SelectSingleNode("./*[local-name()='numFmt']") as XmlElement;
                    if (nf != null) {
                        ds.NumFormat = nf.GetAttribute("formatCode");
                    }
                    dxfList.Add(ds);
                }
            }

            StyleInfo defaultStyle = new StyleInfo();
            defaultStyle.NumFormat = "General";
            defaultStyle.IsDate = false;
            defaultStyle.FontColor = "-";
            defaultStyle.BgColor = "-";
            defaultStyle.FontName = "";
            defaultStyle.FontSize = "";
            defaultStyle.Bold = "-";
            defaultStyle.Italic = "-";
            defaultStyle.Strike = "なし";
            defaultStyle.HAlign = "-";
            defaultStyle.VAlign = "-";
            defaultStyle.Wrap = "-";

            // 4. ブック構造 (xl/workbook.xml + xl/_rels/workbook.xml.rels)
            XmlDocument wbDoc = ReadZipXml(zip, "xl/workbook.xml");
            XmlDocument relsDoc = ReadZipXml(zip, "xl/_rels/workbook.xml.rels");
            Dictionary<string, string> relMap = new Dictionary<string, string>();
            if (relsDoc != null && relsDoc.DocumentElement != null) {
                foreach (XmlElement rel in relsDoc.DocumentElement.SelectNodes("./*[local-name()='Relationship']")) {
                    string rId = rel.GetAttribute("Id");
                    string target = rel.GetAttribute("Target").TrimStart('/');
                    if (target.StartsWith("../")) target = target.Substring(3);
                    if (!target.StartsWith("xl/")) target = "xl/" + target;
                    relMap[rId] = target;
                }
            }

            if (wbDoc == null || wbDoc.DocumentElement == null) return wbResult;
            XmlNodeList sheets = wbDoc.DocumentElement.SelectNodes("./*[local-name()='sheets']/*[local-name()='sheet']");

            List<string> allSheetNames = new List<string>();
            List<bool> allSheetSkipped = new List<bool>();
            foreach (XmlElement sh in sheets) {
                string sName = sh.GetAttribute("name");
                string st = sh.GetAttribute("state");
                bool isHid = (st == "hidden" || st == "veryHidden");
                allSheetNames.Add(sName);
                allSheetSkipped.Add(skipHiddenSheet && isHid);
            }

            // 名前の定義 (definedNames) をブック共通とシート固有に振り分け
            StringBuilder bookGlobalNamesSb = new StringBuilder(512);
            Dictionary<string, StringBuilder> sheetNamesSbMap = new Dictionary<string, StringBuilder>();
            bool bookGlobalNamesEmitted = false;
            XmlNodeList defNames = wbDoc.DocumentElement.SelectNodes("./*[local-name()='definedNames']/*[local-name()='definedName']");
            if (defNames != null) {
                foreach (XmlElement dn in defNames) {
                    string dName = dn.GetAttribute("name");
                    string localIdxStr = dn.GetAttribute("localSheetId");
                    string hiddenAttr = dn.GetAttribute("hidden");
                    string commentAttr = dn.GetAttribute("comment");
                    string refText = dn.InnerText != null ? dn.InnerText.Trim() : "";

                    string targetSheetKey = null;
                    string scopeNote = "ブック全体";
                    if (!string.IsNullOrEmpty(localIdxStr)) {
                        int sIdxLocal;
                        if (int.TryParse(localIdxStr, out sIdxLocal) && sIdxLocal >= 0 && sIdxLocal < allSheetNames.Count) {
                            if (allSheetSkipped[sIdxLocal]) continue;
                            targetSheetKey = allSheetNames[sIdxLocal];
                            scopeNote = "シート固有";
                        }
                    }
                    if (hiddenAttr == "1" || hiddenAttr == "true") scopeNote += " / 非表示";
                    string notePart = !string.IsNullOrEmpty(commentAttr) ? commentAttr : "-";
                    if (targetSheetKey != null) {
                        StringBuilder sSb;
                        if (!sheetNamesSbMap.TryGetValue(targetSheetKey, out sSb)) {
                            sSb = new StringBuilder(256);
                            sheetNamesSbMap[targetSheetKey] = sSb;
                        }
                        AppendExtraRuleRow(sSb, "名前の定義", dName, refText, scopeNote, notePart);
                    } else {
                        AppendExtraRuleRow(bookGlobalNamesSb, "名前の定義", dName, refText, scopeNote, notePart);
                    }
                }
            }

            foreach (XmlElement sh in sheets) {
                string sheetName = sh.GetAttribute("name");
                string state = sh.GetAttribute("state");
                bool isSheetHidden = (state == "hidden" || state == "veryHidden");
                if (skipHiddenSheet && isSheetHidden) continue;

                string rId = sh.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                string sheetPath;
                if (string.IsNullOrEmpty(rId) || !relMap.TryGetValue(rId, out sheetPath)) continue;
                ZipArchiveEntry sheetEntry = FindEntry(zip, sheetPath);
                if (sheetEntry == null) continue;

                if (statusLabel != null) {
                    statusLabel.Text = "処理中 (" + fileIdx + " / " + totalFiles + "): " + fileName + " [" + sheetName + " 読込中]";
                    Application.DoEvents();
                }

                // シートの .rels を読み込む（テーブル解決用）
                Dictionary<string, string> sheetRelMap = new Dictionary<string, string>();
                int lastSlash = sheetPath.LastIndexOf('/');
                string sheetDir = (lastSlash >= 0) ? sheetPath.Substring(0, lastSlash) : "";
                string sheetFile = (lastSlash >= 0) ? sheetPath.Substring(lastSlash + 1) : sheetPath;
                string sheetRelsPath = (string.IsNullOrEmpty(sheetDir) ? "_rels/" : (sheetDir + "/_rels/")) + sheetFile + ".rels";
                XmlDocument shRelsDoc = ReadZipXml(zip, sheetRelsPath);
                if (shRelsDoc != null && shRelsDoc.DocumentElement != null) {
                    foreach (XmlElement rel in shRelsDoc.DocumentElement.SelectNodes("./*[local-name()='Relationship']")) {
                        string srId = rel.GetAttribute("Id");
                        string sTarget = rel.GetAttribute("Target");
                        sheetRelMap[srId] = ResolveRelTarget(sheetDir, sTarget);
                    }
                }

                string defaultColWidth = "8.38";
                string defaultRowHeight = "13.5";
                Dictionary<int, ColMeta> colMetaMap = new Dictionary<int, ColMeta>();
                int maxColSeen = 0;
                int maxUsedRow = 0;
                int maxUsedCol = 0;

                Dictionary<long, string> mergePointMap = new Dictionary<long, string>();
                List<MergeRect> largeMergeRects = new List<MergeRect>();
                StringBuilder mergeCsvSb = new StringBuilder(1024);

                List<RowData> rowDataList = new List<RowData>(256);
                Dictionary<int, RowData> rowDataMap = new Dictionary<int, RowData>();
                Dictionary<long, int> emptyCellStyleMap = new Dictionary<long, int>();
                HashSet<int> hiddenRowSet = new HashSet<int>();
                List<ValidationRule> validationRules = new List<ValidationRule>();
                List<string> tableRelIds = new List<string>();

                StringBuilder sheetExtraRulesSb = new StringBuilder(1024);
                StringBuilder localNamesSb;
                if (sheetNamesSbMap.TryGetValue(sheetName, out localNamesSb)) {
                    sheetExtraRulesSb.Append(localNamesSb.ToString());
                }

                // 条件付き書式用の読み込み状態
                bool inCf = false;
                string cfSqref = "";
                bool inCfRule = false;
                string cfType = "";
                string cfPriority = "";
                string cfOperator = "";
                string cfDxfId = "";
                string cfStopIfTrue = "";
                string cfTextAttr = "";
                List<string> cfFormulas = new List<string>();
                bool inCfFormula = false;
                StringBuilder cfFormulaSb = new StringBuilder(64);

                // 入力規則用の読み込み状態
                bool inDv = false;
                string dvType = "";
                string dvOp = "";
                string dvSqref = "";
                bool inDvF1 = false;
                bool inDvF2 = false;
                StringBuilder dvF1Sb = new StringBuilder(64);
                StringBuilder dvF2Sb = new StringBuilder(64);

                using (Stream shStream = sheetEntry.Open()) {
                    XmlReaderSettings rs = new XmlReaderSettings();
                    rs.IgnoreWhitespace = true;
                    using (XmlReader xr = XmlReader.Create(shStream, rs)) {
                        int rowCounter = 0;
                        int lastRowNum = 0;
                        bool inRow = false;
                        RowData curRowData = null;
                        int lastColInRow = 0;

                        bool inCell = false;
                        bool inF = false;
                        bool inV = false;
                        bool inIs = false;
                        bool inIsT = false;
                        string cRef = "";
                        string cType = "";
                        int sIdx = 0;
                        int colIdx = 0;
                        StringBuilder fSb = new StringBuilder(64);
                        StringBuilder vSb = new StringBuilder(64);
                        StringBuilder isSb = new StringBuilder(64);

                        while (xr.Read()) {
                            XmlNodeType nt = xr.NodeType;
                            if (nt == XmlNodeType.Element) {
                                string ln = xr.LocalName;
                                if (!inRow && !inCf && !inDv) {
                                    if (ln == "row") {
                                        rowCounter++;
                                        if (statusLabel != null && (rowCounter % 300 == 0)) {
                                            statusLabel.Text = "処理中 (" + fileIdx + " / " + totalFiles + "): " + fileName + " [" + sheetName + " : " + rowCounter + " 行読込中]";
                                            Application.DoEvents();
                                        }
                                        string rAttr = xr.GetAttribute("r");
                                        int curAbsRow = !string.IsNullOrEmpty(rAttr) ? int.Parse(rAttr) : (lastRowNum + 1);
                                        lastRowNum = curAbsRow;

                                        string rHidAttr = xr.GetAttribute("hidden");
                                        bool rHid = (rHidAttr == "1" || rHidAttr == "true");
                                        if (rHid) hiddenRowSet.Add(curAbsRow);
                                        if (skipHiddenRow && rHid) {
                                            if (!xr.IsEmptyElement) xr.Skip();
                                            continue;
                                        }
                                        if (xr.IsEmptyElement) continue;

                                        string rHt = xr.GetAttribute("ht");
                                        curRowData = new RowData();
                                        curRowData.RowNum = curAbsRow;
                                        curRowData.Height = !string.IsNullOrEmpty(rHt) ? rHt : defaultRowHeight;
                                        curRowData.Visible = rHid ? "非表示" : "表示";
                                        lastColInRow = 0;
                                        inRow = true;
                                    } else if (ln == "sheetFormatPr") {
                                        string dcw = xr.GetAttribute("defaultColWidth");
                                        string drh = xr.GetAttribute("defaultRowHeight");
                                        if (!string.IsNullOrEmpty(dcw)) defaultColWidth = dcw;
                                        if (!string.IsNullOrEmpty(drh)) defaultRowHeight = drh;
                                    } else if (ln == "col") {
                                        string minAttr = xr.GetAttribute("min");
                                        string maxAttr = xr.GetAttribute("max");
                                        int cMin, cMax;
                                        if (int.TryParse(minAttr, out cMin) && int.TryParse(maxAttr, out cMax)) {
                                            string cW = xr.GetAttribute("width");
                                            if (string.IsNullOrEmpty(cW)) cW = defaultColWidth;
                                            string hidA = xr.GetAttribute("hidden");
                                            string cVis = (hidA == "1" || hidA == "true") ? "非表示" : "表示";
                                            int limitMax = Math.Min(cMax, 16384);
                                            if (cMin <= 1000) {
                                                ColMeta cm = new ColMeta();
                                                cm.Width = cW;
                                                cm.Visible = cVis;
                                                for (int ci = cMin; ci <= limitMax; ci++) {
                                                    colMetaMap[ci] = cm;
                                                    if (ci > maxColSeen) maxColSeen = ci;
                                                }
                                            }
                                        }
                                    } else if (ln == "mergeCell") {
                                        string mRef = xr.GetAttribute("ref");
                                        if (!string.IsNullOrEmpty(mRef) && mRef.Contains(":")) {
                                            int colonPos = mRef.IndexOf(':');
                                            string p1Str = mRef.Substring(0, colonPos);
                                            string p2Str = mRef.Substring(colonPos + 1);
                                            int r1, c1, r2, c2;
                                            ParseCellRef(p1Str, out c1, out r1);
                                            ParseCellRef(p2Str, out c2, out r2);
                                            int mRows = r2 - r1 + 1;
                                            int mCols = c2 - c1 + 1;
                                            AppendCsvField(mergeCsvSb, mRef);
                                            mergeCsvSb.Append(',').Append(p1Str).Append(',').Append(p2Str)
                                                .Append(',').Append(mRows).Append(',').Append(mCols).Append("\r\n");

                                            long area = (long)mRows * (long)mCols;
                                            if (area <= 1000) {
                                                for (int mr = r1; mr <= r2; mr++) {
                                                    for (int mc = c1; mc <= c2; mc++) {
                                                        mergePointMap[MakeCellKey(mr, mc)] = mRef;
                                                    }
                                                }
                                            } else {
                                                MergeRect rect = new MergeRect();
                                                rect.R1 = r1; rect.C1 = c1; rect.R2 = r2; rect.C2 = c2; rect.Addr = mRef;
                                                largeMergeRects.Add(rect);
                                            }
                                        }
                                    } else if (ln == "conditionalFormatting") {
                                        cfSqref = xr.GetAttribute("sqref") ?? "";
                                        if (!xr.IsEmptyElement) inCf = true;
                                    } else if (ln == "dataValidation") {
                                        dvType = xr.GetAttribute("type") ?? "";
                                        dvOp = xr.GetAttribute("operator") ?? "";
                                        dvSqref = xr.GetAttribute("sqref") ?? "";
                                        dvF1Sb.Length = 0;
                                        dvF2Sb.Length = 0;
                                        inDvF1 = false;
                                        inDvF2 = false;
                                        if (xr.IsEmptyElement) {
                                            if (!string.IsNullOrEmpty(dvSqref)) {
                                                ValidationRule vr = new ValidationRule();
                                                vr.Sqref = dvSqref;
                                                vr.Label = FormatValidationLabel(dvType, dvOp, "", "");
                                                validationRules.Add(vr);
                                            }
                                        } else {
                                            inDv = true;
                                        }
                                    } else if (ln == "tablePart") {
                                        string tRid = xr.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                                        if (!string.IsNullOrEmpty(tRid)) tableRelIds.Add(tRid);
                                    }
                                } else if (inCf) {
                                    if (!inCfRule && ln == "cfRule") {
                                        cfType = xr.GetAttribute("type") ?? "";
                                        cfPriority = xr.GetAttribute("priority") ?? "";
                                        cfOperator = xr.GetAttribute("operator") ?? "";
                                        cfDxfId = xr.GetAttribute("dxfId") ?? "";
                                        cfStopIfTrue = xr.GetAttribute("stopIfTrue") ?? "";
                                        cfTextAttr = xr.GetAttribute("text") ?? "";
                                        cfFormulas.Clear();
                                        inCfFormula = false;
                                        if (xr.IsEmptyElement) {
                                            // 空要素のcfRule
                                            string condText = GetCfTypeLabel(cfType);
                                            if (!string.IsNullOrEmpty(cfOperator)) condText += " (" + GetOperatorLabel(cfOperator) + ")";
                                            if (!string.IsNullOrEmpty(cfTextAttr)) condText += ": \"" + cfTextAttr + "\"";
                                            string fmtText = FormatDxfLabel(cfDxfId, dxfList, cfStopIfTrue);
                                            AppendExtraRuleRow(sheetExtraRulesSb, "条件付き書式", "優先順:" + cfPriority, cfSqref, condText, fmtText);
                                        } else {
                                            inCfRule = true;
                                        }
                                    } else if (inCfRule && ln == "formula") {
                                        cfFormulaSb.Length = 0;
                                        if (!xr.IsEmptyElement) inCfFormula = true;
                                    }
                                } else if (inDv) {
                                    if (ln == "formula1") {
                                        dvF1Sb.Length = 0;
                                        if (!xr.IsEmptyElement) inDvF1 = true;
                                    } else if (ln == "formula2") {
                                        dvF2Sb.Length = 0;
                                        if (!xr.IsEmptyElement) inDvF2 = true;
                                    }
                                } else if (inRow) {
                                    if (!inCell) {
                                        if (ln == "c") {
                                            cRef = xr.GetAttribute("r");
                                            cType = xr.GetAttribute("t");
                                            string sAttr = xr.GetAttribute("s");
                                            sIdx = 0;
                                            if (!string.IsNullOrEmpty(sAttr)) int.TryParse(sAttr, out sIdx);

                                            if (!string.IsNullOrEmpty(cRef)) {
                                                int tmpR;
                                                ParseCellRef(cRef, out colIdx, out tmpR);
                                            } else {
                                                colIdx = lastColInRow + 1;
                                                cRef = ColIndexToLetter(colIdx) + curRowData.RowNum.ToString();
                                            }
                                            lastColInRow = colIdx;
                                            if (colIdx > maxColSeen) maxColSeen = colIdx;

                                            fSb.Length = 0;
                                            vSb.Length = 0;
                                            isSb.Length = 0;
                                            inF = false;
                                            inV = false;
                                            inIs = false;
                                            inIsT = false;
                                            if (xr.IsEmptyElement) {
                                                if (sIdx > 0) emptyCellStyleMap[MakeCellKey(curRowData.RowNum, colIdx)] = sIdx;
                                            } else {
                                                inCell = true;
                                            }
                                        }
                                    } else {
                                        if (ln == "f") {
                                            if (!xr.IsEmptyElement) inF = true;
                                        } else if (ln == "v") {
                                            if (!xr.IsEmptyElement) inV = true;
                                        } else if (ln == "is") {
                                            if (!xr.IsEmptyElement) inIs = true;
                                        } else if (inIs && ln == "t") {
                                            if (!xr.IsEmptyElement) inIsT = true;
                                        }
                                    }
                                }
                            } else if (nt == XmlNodeType.Text || nt == XmlNodeType.CDATA || nt == XmlNodeType.SignificantWhitespace || nt == XmlNodeType.Whitespace) {
                                if (inCell) {
                                    if (inF) fSb.Append(xr.Value);
                                    else if (inV) vSb.Append(xr.Value);
                                    else if (inIsT) isSb.Append(xr.Value);
                                } else if (inCfFormula) {
                                    cfFormulaSb.Append(xr.Value);
                                } else if (inDvF1) {
                                    dvF1Sb.Append(xr.Value);
                                } else if (inDvF2) {
                                    dvF2Sb.Append(xr.Value);
                                }
                            } else if (nt == XmlNodeType.EndElement) {
                                string ln = xr.LocalName;
                                if (inCell) {
                                    if (ln == "f") {
                                        inF = false;
                                    } else if (ln == "v") {
                                        inV = false;
                                    } else if (ln == "t" && inIsT) {
                                        inIsT = false;
                                    } else if (ln == "is") {
                                        inIs = false;
                                        vSb.Length = 0;
                                        vSb.Append(isSb.ToString());
                                    } else if (ln == "c") {
                                        inCell = false;
                                        inF = false;
                                        inV = false;
                                        inIs = false;
                                        inIsT = false;

                                        string fText = fSb.ToString();
                                        string vText = vSb.ToString();
                                        string formulaStr = !string.IsNullOrEmpty(fText) ? ("=" + fText) : "";
                                        StyleInfo styleObj = (sIdx >= 0 && sIdx < cellXfCache.Count) ? cellXfCache[sIdx] : defaultStyle;
                                        string disp = "";
                                        bool isRichText = false;
                                        string richFontColor = null;
                                        string richStrike = null;

                                        if (cType == "s" && !string.IsNullOrEmpty(vText)) {
                                            int sstIdx;
                                            if (int.TryParse(vText, out sstIdx) && sstIdx >= 0 && sstIdx < sstList.Count) {
                                                SstEntry se = sstList[sstIdx];
                                                disp = se.Text;
                                                if (se.HasRich) {
                                                    isRichText = true;
                                                    richFontColor = se.FontColor;
                                                    richStrike = se.Strike;
                                                }
                                            }
                                        } else if (cType == "b") {
                                            disp = (vText == "1") ? "TRUE" : "FALSE";
                                        } else if (cType == "str" || cType == "inlineStr" || cType == "e") {
                                            disp = vText;
                                        } else if (!string.IsNullOrEmpty(vText)) {
                                            if (styleObj.IsDate) {
                                                double dVal;
                                                if (double.TryParse(vText, NumberStyles.Float, CultureInfo.InvariantCulture, out dVal)) {
                                                    try {
                                                        DateTime dt = DateTime.FromOADate(dVal);
                                                        if (dt.TimeOfDay.TotalSeconds == 0) disp = dt.ToString("yyyy/MM/dd");
                                                        else disp = dt.ToString("yyyy/MM/dd HH:mm:ss");
                                                    } catch {
                                                        disp = vText;
                                                    }
                                                } else {
                                                    disp = vText;
                                                }
                                            } else {
                                                disp = vText;
                                            }
                                        }

                                        if (!string.IsNullOrWhiteSpace(disp) || !string.IsNullOrEmpty(formulaStr)) {
                                            if (colIdx > curRowData.LastNonEmptyCol) curRowData.LastNonEmptyCol = colIdx;
                                            if (curRowData.RowNum > maxUsedRow) maxUsedRow = curRowData.RowNum;
                                            if (colIdx > maxUsedCol) maxUsedCol = colIdx;
                                            CellItem ci = new CellItem();
                                            ci.RowIndex = curRowData.RowNum;
                                            ci.ColIndex = colIdx;
                                            ci.Address = cRef;
                                            ci.Disp = disp;
                                            ci.Formula = formulaStr;
                                            ci.Style = styleObj;
                                            ci.IsRich = isRichText;
                                            ci.RichColor = richFontColor;
                                            ci.RichStrike = richStrike;
                                            curRowData.Cells.Add(ci);
                                        } else if (sIdx > 0) {
                                            emptyCellStyleMap[MakeCellKey(curRowData.RowNum, colIdx)] = sIdx;
                                        }
                                    }
                                } else if (inRow && ln == "row") {
                                    inRow = false;
                                    rowDataMap[curRowData.RowNum] = curRowData;
                                    if (curRowData.LastNonEmptyCol > 0) {
                                        rowDataList.Add(curRowData);
                                    }
                                    curRowData = null;
                                } else if (inCf) {
                                    if (inCfFormula && ln == "formula") {
                                        inCfFormula = false;
                                        cfFormulas.Add(cfFormulaSb.ToString());
                                    } else if (inCfRule && ln == "cfRule") {
                                        inCfRule = false;
                                        string condText = GetCfTypeLabel(cfType);
                                        if (!string.IsNullOrEmpty(cfOperator)) condText += " (" + GetOperatorLabel(cfOperator) + ")";
                                        if (!string.IsNullOrEmpty(cfTextAttr)) condText += " \"" + cfTextAttr + "\"";
                                        if (cfFormulas.Count > 0) condText += ": " + string.Join(" / ", cfFormulas.ToArray());
                                        string fmtText = FormatDxfLabel(cfDxfId, dxfList, cfStopIfTrue);
                                        AppendExtraRuleRow(sheetExtraRulesSb, "条件付き書式", "優先順:" + cfPriority, cfSqref, condText, fmtText);
                                    } else if (ln == "conditionalFormatting") {
                                        inCf = false;
                                    }
                                } else if (inDv) {
                                    if (inDvF1 && ln == "formula1") {
                                        inDvF1 = false;
                                    } else if (inDvF2 && ln == "formula2") {
                                        inDvF2 = false;
                                    } else if (ln == "dataValidation") {
                                        inDv = false;
                                        if (!string.IsNullOrEmpty(dvSqref)) {
                                            ValidationRule vr = new ValidationRule();
                                            vr.Sqref = dvSqref;
                                            vr.Label = FormatValidationLabel(dvType, dvOp, dvF1Sb.ToString(), dvF2Sb.ToString());
                                            validationRules.Add(vr);
                                        }
                                    }
                                }
                            }
                        }
                    }
                }

                // テーブルオブジェクト (xl/tables/table*.xml) の読み込み
                foreach (string tRid in tableRelIds) {
                    string tPath;
                    if (!sheetRelMap.TryGetValue(tRid, out tPath)) continue;
                    XmlDocument tDoc = ReadZipXml(zip, tPath);
                    if (tDoc == null || tDoc.DocumentElement == null) continue;
                    XmlElement tRoot = tDoc.DocumentElement;
                    string tName = tRoot.GetAttribute("displayName");
                    if (string.IsNullOrEmpty(tName)) tName = tRoot.GetAttribute("name");
                    string tRef = tRoot.GetAttribute("ref");
                    string totalsCnt = tRoot.GetAttribute("totalsRowCount");

                    List<string> colNames = new List<string>();
                    foreach (XmlElement tc in tRoot.SelectNodes("./*[local-name()='tableColumns']/*[local-name()='tableColumn']")) {
                        string cn = tc.GetAttribute("name");
                        if (!string.IsNullOrEmpty(cn)) colNames.Add(cn);
                    }
                    string condCols = "列: " + string.Join(", ", colNames.ToArray());
                    if (!string.IsNullOrEmpty(totalsCnt) && totalsCnt != "0") condCols += " (集計行あり)";

                    XmlElement tStyle = tRoot.SelectSingleNode("./*[local-name()='tableStyleInfo']") as XmlElement;
                    string styleName = tStyle != null ? tStyle.GetAttribute("name") : "-";
                    if (string.IsNullOrEmpty(styleName)) styleName = "-";

                    AppendExtraRuleRow(sheetExtraRulesSb, "テーブル", tName, tRef, condCols, "スタイル: " + styleName);
                }

                // 入力規則をセル座標へ展開（広範囲指定は maxUsedRow / maxUsedCol でクリップ）
                Dictionary<long, string> cellValidationMap = new Dictionary<long, string>();
                List<long> validationKeys = new List<long>();
                foreach (ValidationRule vr in validationRules) {
                    string[] tokens = vr.Sqref.Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
                    foreach (string tok in tokens) {
                        int r1, c1, r2, c2;
                        if (!ParseRangeToken(tok, out r1, out c1, out r2, out c2)) continue;
                        bool isFullCol = (r1 == 1 && r2 >= 1048576) || (r2 > maxUsedRow && r2 >= 100000);
                        bool isFullRow = (c1 == 1 && c2 >= 16384) || (c2 > maxUsedCol && c2 >= 1000);
                        if (isFullCol) r2 = maxUsedRow;
                        if (isFullRow) c2 = maxUsedCol;
                        if (r2 <= 0 || c2 <= 0 || r1 > r2 || c1 > c2) continue;

                        long area = (long)(r2 - r1 + 1) * (long)(c2 - c1 + 1);
                        if (area > 200000) {
                            if (maxUsedRow > 0 && r2 > maxUsedRow) r2 = maxUsedRow;
                            if (maxUsedCol > 0 && c2 > maxUsedCol) c2 = maxUsedCol;
                        }
                        if (r1 > r2 || c1 > c2) continue;

                        for (int rr = r1; rr <= r2; rr++) {
                            if (skipHiddenRow && hiddenRowSet.Contains(rr)) continue;
                            for (int cc = c1; cc <= c2; cc++) {
                                if (cc > maxColSeen) maxColSeen = cc;
                                long k = MakeCellKey(rr, cc);
                                string existing;
                                if (cellValidationMap.TryGetValue(k, out existing)) {
                                    cellValidationMap[k] = existing + " / " + vr.Label;
                                } else {
                                    cellValidationMap[k] = vr.Label;
                                    validationKeys.Add(k);
                                }
                            }
                        }
                    }
                }

                // [表示値]・[行高]・[セル詳細] の構築
                StringBuilder rowMetaCsvSb = new StringBuilder(4096);
                StringBuilder displayCsvSb = new StringBuilder(32768);
                StringBuilder detailCsvSb = new StringBuilder(65536);
                int validRowsInSheet = 0;

                HashSet<long> existingCellKeys = new HashSet<long>();
                List<CellItem> allDetailCells = new List<CellItem>(1024);

                foreach (RowData rd in rowDataList) {
                    rowMetaCsvSb.Append(rd.RowNum).Append(',').Append(rd.Height).Append(',').Append(rd.Visible).Append("\r\n");
                    string[] dispArr = new string[rd.LastNonEmptyCol];
                    for (int i = 0; i < rd.Cells.Count; i++) {
                        CellItem rc = rd.Cells[i];
                        if (rc.ColIndex >= 1 && rc.ColIndex <= rd.LastNonEmptyCol) {
                            dispArr[rc.ColIndex - 1] = rc.Disp;
                        }
                        long k = MakeCellKey(rc.RowIndex, rc.ColIndex);
                        existingCellKeys.Add(k);
                        string vLabel;
                        rc.Validation = cellValidationMap.TryGetValue(k, out vLabel) ? vLabel : "-";
                        allDetailCells.Add(rc);
                    }
                    for (int ci = 0; ci < rd.LastNonEmptyCol; ci++) {
                        if (ci > 0) displayCsvSb.Append(',');
                        if (dispArr[ci] != null) AppendCsvField(displayCsvSb, dispArr[ci]);
                    }
                    displayCsvSb.Append("\r\n");
                    validRowsInSheet++;
                }

                // 空セルだが入力規則が設定されているセルを [セル詳細] に追加
                foreach (long vk in validationKeys) {
                    if (existingCellKeys.Contains(vk)) continue;
                    int rr = (int)(vk >> 20);
                    int cc = (int)(vk & 0xFFFFF);
                    CellItem emptyCi = new CellItem();
                    emptyCi.RowIndex = rr;
                    emptyCi.ColIndex = cc;
                    emptyCi.Address = ColIndexToLetter(cc) + rr.ToString();
                    emptyCi.Disp = "";
                    emptyCi.Formula = "";
                    int stIdx;
                    if (emptyCellStyleMap.TryGetValue(vk, out stIdx) && stIdx >= 0 && stIdx < cellXfCache.Count) {
                        emptyCi.Style = cellXfCache[stIdx];
                    } else {
                        emptyCi.Style = defaultStyle;
                    }
                    emptyCi.IsRich = false;
                    emptyCi.Validation = cellValidationMap[vk];
                    allDetailCells.Add(emptyCi);
                }

                if (allDetailCells.Count > 0) {
                    allDetailCells.Sort(delegate(CellItem a, CellItem b) {
                        int cmp = a.RowIndex.CompareTo(b.RowIndex);
                        return cmp != 0 ? cmp : a.ColIndex.CompareTo(b.ColIndex);
                    });

                    for (int i = 0; i < allDetailCells.Count; i++) {
                        CellItem rc = allDetailCells[i];
                        string mergeAddr = "";
                        string mVal;
                        if (mergePointMap.TryGetValue(MakeCellKey(rc.RowIndex, rc.ColIndex), out mVal)) {
                            mergeAddr = mVal;
                        } else if (largeMergeRects.Count > 0) {
                            for (int li = 0; li < largeMergeRects.Count; li++) {
                                MergeRect mr = largeMergeRects[li];
                                if (rc.RowIndex >= mr.R1 && rc.RowIndex <= mr.R2 && rc.ColIndex >= mr.C1 && rc.ColIndex <= mr.C2) {
                                    mergeAddr = mr.Addr;
                                    break;
                                }
                            }
                        }

                        StyleInfo st = rc.Style;
                        string fColor = (rc.IsRich && rc.RichColor != null) ? rc.RichColor : st.FontColor;
                        string fStrike = (rc.IsRich && rc.RichStrike != null) ? rc.RichStrike : st.Strike;
                        ColMeta cm;
                        string cWidth = colMetaMap.TryGetValue(rc.ColIndex, out cm) ? cm.Width : defaultColWidth;
                        RowData rMeta;
                        string rHeight = rowDataMap.TryGetValue(rc.RowIndex, out rMeta) ? rMeta.Height : defaultRowHeight;

                        AppendCsvField(detailCsvSb, rc.Address); detailCsvSb.Append(',');
                        detailCsvSb.Append(rc.RowIndex).Append(',');
                        detailCsvSb.Append(rc.ColIndex).Append(',');
                        AppendCsvField(detailCsvSb, rc.Disp); detailCsvSb.Append(',');
                        AppendCsvField(detailCsvSb, rc.Formula); detailCsvSb.Append(',');
                        AppendCsvField(detailCsvSb, st.NumFormat); detailCsvSb.Append(',');
                        AppendCsvField(detailCsvSb, fColor); detailCsvSb.Append(',');
                        AppendCsvField(detailCsvSb, st.BgColor); detailCsvSb.Append(',');
                        AppendCsvField(detailCsvSb, st.FontName); detailCsvSb.Append(',');
                        AppendCsvField(detailCsvSb, st.FontSize); detailCsvSb.Append(',');
                        detailCsvSb.Append(st.Bold).Append(',');
                        detailCsvSb.Append(st.Italic).Append(',');
                        AppendCsvField(detailCsvSb, fStrike); detailCsvSb.Append(',');
                        AppendCsvField(detailCsvSb, st.HAlign); detailCsvSb.Append(',');
                        AppendCsvField(detailCsvSb, st.VAlign); detailCsvSb.Append(',');
                        detailCsvSb.Append(st.Wrap).Append(',');
                        AppendCsvField(detailCsvSb, mergeAddr); detailCsvSb.Append(',');
                        detailCsvSb.Append(rHeight).Append(',');
                        detailCsvSb.Append(cWidth).Append(',');
                        AppendCsvField(detailCsvSb, rc.Validation); detailCsvSb.Append("\r\n");
                    }
                }

                string shapeSection = BuildShapeSection(zip, sheetPath, sheetDir, sheetFile, sheetRelMap, colMetaMap, rowDataMap, defaultColWidth, defaultRowHeight, themeColors);
                string chartSection = BuildChartSection(zip, sheetPath, sheetRelMap, colMetaMap, rowDataMap, defaultColWidth, defaultRowHeight);
                if (validRowsInSheet > 0 || allDetailCells.Count > 0 || sheetExtraRulesSb.Length > 0 || (!bookGlobalNamesEmitted && bookGlobalNamesSb.Length > 0) || shapeSection.Length > 0 || chartSection.Length > 0) {
                    if (!bookGlobalNamesEmitted && bookGlobalNamesSb.Length > 0) {
                        sheetExtraRulesSb.Insert(0, bookGlobalNamesSb.ToString());
                        bookGlobalNamesEmitted = true;
                    }
                    StringBuilder sheetSb = new StringBuilder(displayCsvSb.Length + detailCsvSb.Length + sheetExtraRulesSb.Length + 2048);
                    string sheetStateTag = isSheetHidden ? " [非表示シート]" : "";
                    sheetSb.Append("【").Append(relPath).Append("】【").Append(sheetName).Append("】").Append(sheetStateTag).Append("\r\n");

                    sheetSb.Append("[表示値]\r\n");
                    sheetSb.Append(displayCsvSb.ToString());
                    sheetSb.Append("\r\n");

                    sheetSb.Append("[セル詳細]\r\n");
                    sheetSb.Append("アドレス,行番号,列番号,表示値,数式,表示形式,文字色,背景色,フォント,サイズ,太字,斜体,取り消し線,横配置,縦配置,折り返し,結合セルアドレス,行高,列幅,入力規則\r\n");
                    sheetSb.Append(detailCsvSb.ToString());
                    sheetSb.Append("\r\n");

                    sheetSb.Append("[列幅]\r\n");
                    sheetSb.Append("列,列番号,列幅,表示状態\r\n");
                    for (int ci = 1; ci <= maxColSeen; ci++) {
                        string cLetter = ColIndexToLetter(ci);
                        ColMeta cm;
                        if (colMetaMap.TryGetValue(ci, out cm)) {
                            sheetSb.Append(cLetter).Append(',').Append(ci).Append(',').Append(cm.Width).Append(',').Append(cm.Visible).Append("\r\n");
                        } else {
                            sheetSb.Append(cLetter).Append(',').Append(ci).Append(',').Append(defaultColWidth).Append(",表示\r\n");
                        }
                    }
                    sheetSb.Append("\r\n");

                    sheetSb.Append("[行高]\r\n");
                    sheetSb.Append("行番号,行高,表示状態\r\n");
                    sheetSb.Append(rowMetaCsvSb.ToString());
                    sheetSb.Append("\r\n");

                    sheetSb.Append("[結合セル]\r\n");
                    sheetSb.Append("結合セルアドレス,開始セル,終了セル,行数,列数\r\n");
                    sheetSb.Append(mergeCsvSb.ToString());
                    sheetSb.Append("\r\n");

                    sheetSb.Append("[条件付き書式・範囲設定]\r\n");
                    sheetSb.Append("設定種別,名前・優先順,対象範囲,条件・参照先,設定書式・備考\r\n");
                    sheetSb.Append(sheetExtraRulesSb.ToString());
                    sheetSb.Append("\r\n");

                    if (shapeSection.Length > 0) {
                        sheetSb.Append(shapeSection);
                    }
                    if (chartSection.Length > 0) {
                        sheetSb.Append(chartSection);
                    }

                    FastSheetResult res = new FastSheetResult();
                    res.SheetName = sheetName;
                    res.RowCount = validRowsInSheet;
                    res.Block = sheetSb.ToString();
                    res.Chars = res.Block.Length;
                    wbResult.Sheets.Add(res);
                }
            }
        }
        return wbResult;
    }

    private static string FormatDxfLabel(string dxfIdStr, List<DxfStyleInfo> dxfList, string stopIfTrue) {
        List<string> parts = new List<string>();
        int dxfId;
        if (!string.IsNullOrEmpty(dxfIdStr) && int.TryParse(dxfIdStr, out dxfId) && dxfId >= 0 && dxfId < dxfList.Count) {
            DxfStyleInfo ds = dxfList[dxfId];
            if (!string.IsNullOrEmpty(ds.FontColor)) parts.Add("文字色:" + ds.FontColor);
            if (!string.IsNullOrEmpty(ds.BgColor)) parts.Add("背景色:" + ds.BgColor);
            if (!string.IsNullOrEmpty(ds.Bold)) parts.Add(ds.Bold);
            if (!string.IsNullOrEmpty(ds.Italic)) parts.Add(ds.Italic);
            if (!string.IsNullOrEmpty(ds.Strike)) parts.Add("取消線:" + ds.Strike);
            if (!string.IsNullOrEmpty(ds.NumFormat)) parts.Add("表示形式:" + ds.NumFormat);
        }
        if (stopIfTrue == "1" || stopIfTrue == "true") {
            parts.Add("条件を満たす場合は停止");
        }
        return parts.Count > 0 ? string.Join(" / ", parts.ToArray()) : "-";
    }
    // ===== 図形・画像 (drawing) の読み取り =====
    private class ShapeGrid {
        public Dictionary<int, ColMeta> Cols;
        public Dictionary<int, RowData> Rows;
        public double DefColW;
        public double DefRowH;
        private Dictionary<int, double> colLeftCache = new Dictionary<int, double>();
        private Dictionary<int, double> rowTopCache = new Dictionary<int, double>();

        public double ColWidthPt(int col1) {
            double w = DefColW;
            ColMeta cm;
            if (Cols.TryGetValue(col1, out cm)) {
                double v;
                if (double.TryParse(cm.Width, NumberStyles.Float, CultureInfo.InvariantCulture, out v)) w = v;
            }
            if (w <= 0) return 0;
            double px = Math.Floor(((256.0 * w + Math.Floor(128.0 / 7.0)) / 256.0) * 7.0);
            return px * 0.75;
        }

        public double RowHeightPt(int row1) {
            RowData rd;
            if (Rows.TryGetValue(row1, out rd)) {
                double v;
                if (double.TryParse(rd.Height, NumberStyles.Float, CultureInfo.InvariantCulture, out v)) return v;
            }
            return DefRowH;
        }

        // 0始まり列インデックスの左端 pt
        public double ColLeft(int col0) {
            double v;
            if (colLeftCache.TryGetValue(col0, out v)) return v;
            double acc = 0;
            for (int i = 0; i < col0; i++) acc += ColWidthPt(i + 1);
            colLeftCache[col0] = acc;
            return acc;
        }

        public double RowTop(int row0) {
            double v;
            if (rowTopCache.TryGetValue(row0, out v)) return v;
            double acc = 0;
            for (int i = 0; i < row0; i++) acc += RowHeightPt(i + 1);
            rowTopCache[row0] = acc;
            return acc;
        }

        public void LocateCol(double pt, out int col0, out double offPt) {
            int i = 0;
            double acc = 0;
            while (i < 20000) {
                double w = ColWidthPt(i + 1);
                if (pt < acc + w) break;
                acc += w;
                i++;
            }
            col0 = i;
            offPt = pt - acc;
        }

        public void LocateRow(double pt, out int row0, out double offPt) {
            int i = 0;
            double acc = 0;
            while (i < 2000000) {
                double h = RowHeightPt(i + 1);
                if (pt < acc + h) break;
                acc += h;
                i++;
            }
            row0 = i;
            offPt = pt - acc;
        }
    }

    private class ShapeCtx {
        public ShapeGrid Grid;
        public string[] ThemeColors;
        public Dictionary<string, string> MediaRels = new Dictionary<string, string>();
        public int Z = 0;
    }

    private static List<XmlElement> ChildElems(XmlNode node) {
        if (node == null) return new List<XmlElement>();
        return node.ChildNodes.Cast<XmlNode>().OfType<XmlElement>().ToList();
    }

    private static XmlElement ChildElem(XmlNode node, string localName) {
        return ChildElems(node).FirstOrDefault(e => e.LocalName == localName);
    }

    private static XmlElement DescElem(XmlNode node, string localName) {
        if (node == null) return null;
        return node.SelectNodes(".//*").Cast<XmlNode>().OfType<XmlElement>().FirstOrDefault(e => e.LocalName == localName);
    }

    private static double AttrD(XmlElement e, string name, double def) {
        if (e == null) return def;
        double v;
        if (double.TryParse(e.GetAttribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out v)) return v;
        return def;
    }

    private static bool AttrTrue(XmlElement e, string name) {
        if (e == null) return false;
        string v = e.GetAttribute(name);
        return v == "1" || v == "true";
    }

    private static string FmtPt(double v) {
        double r = Math.Round(v, 2, MidpointRounding.AwayFromZero);
        if (r == 0) r = 0;
        return r.ToString("0.00", CultureInfo.InvariantCulture);
    }

    private static string ShapeColorLabel(string hex) {
        if (string.IsNullOrEmpty(hex)) return "";
        return FormatColorLabel(hex);
    }

    private static int ThemeIndexFromScheme(string val) {
        switch (val) {
            case "lt1": case "bg1": return 0;
            case "dk1": case "tx1": return 1;
            case "lt2": case "bg2": return 2;
            case "dk2": case "tx2": return 3;
            case "accent1": return 4;
            case "accent2": return 5;
            case "accent3": return 6;
            case "accent4": return 7;
            case "accent5": return 8;
            case "accent6": return 9;
            case "hlink": return 10;
            case "folHlink": return 11;
            default: return -1;
        }
    }

    // solidFill 要素から色を解決する（drawingML の val 属性）
    private static string ResolveDrawingFillColor(XmlElement solidFill, string[] themeColors) {
        if (solidFill == null) return "";
        XmlElement c = ChildElems(solidFill).FirstOrDefault();
        if (c == null) return "";
        string hex = null;
        if (c.LocalName == "srgbClr") {
            hex = "#" + c.GetAttribute("val").ToUpperInvariant();
        } else if (c.LocalName == "schemeClr") {
            int idx = ThemeIndexFromScheme(c.GetAttribute("val"));
            if (idx >= 0 && themeColors != null && idx < themeColors.Length) hex = themeColors[idx];
        } else if (c.LocalName == "sysClr") {
            if (c.HasAttribute("lastClr")) hex = "#" + c.GetAttribute("lastClr").ToUpperInvariant();
        } else if (c.LocalName == "prstClr") {
            hex = LookupPresetColor(c.GetAttribute("val"));
        }
        if (hex == null) return "";
        return hex;
    }

    private static string BuildShapeSection(
        ZipArchive zip, string sheetPath, string sheetDir, string sheetFile,
        Dictionary<string, string> sheetRelMap,
        Dictionary<int, ColMeta> colMetaMap, Dictionary<int, RowData> rowDataMap,
        string defaultColWidth, string defaultRowHeight, string[] themeColors
    ) {
        try {
            XmlDocument shDoc = ReadZipXml(zip, sheetPath);
            if (shDoc == null || shDoc.DocumentElement == null) return "";
            List<string> drawingPaths = shDoc.DocumentElement.SelectNodes(".//*").Cast<XmlNode>().OfType<XmlElement>()
                .Where(e => e.LocalName == "drawing")
                .Select(e => e.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"))
                .Where(id => !string.IsNullOrEmpty(id) && sheetRelMap.ContainsKey(id))
                .Select(id => sheetRelMap[id])
                .ToList();
            if (drawingPaths.Count == 0) return "";

            ShapeCtx ctx = new ShapeCtx();
            ctx.ThemeColors = themeColors;
            ctx.Grid = new ShapeGrid();
            ctx.Grid.Cols = colMetaMap;
            ctx.Grid.Rows = rowDataMap;
            double d;
            ctx.Grid.DefColW = double.TryParse(defaultColWidth, NumberStyles.Float, CultureInfo.InvariantCulture, out d) ? d : 8.38;
            ctx.Grid.DefRowH = double.TryParse(defaultRowHeight, NumberStyles.Float, CultureInfo.InvariantCulture, out d) ? d : 13.5;

            StringBuilder sb = new StringBuilder();
            foreach (string dPath in drawingPaths) {
                XmlDocument dDoc = ReadZipXml(zip, dPath);
                if (dDoc == null || dDoc.DocumentElement == null) continue;
                int slash = dPath.LastIndexOf('/');
                string dDir = slash >= 0 ? dPath.Substring(0, slash) : "";
                string dFile = slash >= 0 ? dPath.Substring(slash + 1) : dPath;
                string dRels = (dDir.Length > 0 ? dDir + "/" : "") + "_rels/" + dFile + ".rels";
                ctx.MediaRels = new Dictionary<string, string>();
                XmlDocument drDoc = ReadZipXml(zip, dRels);
                if (drDoc != null && drDoc.DocumentElement != null) {
                    ChildElems(drDoc.DocumentElement).Where(r => r.LocalName == "Relationship").ToList()
                        .ForEach(r => { ctx.MediaRels[r.GetAttribute("Id")] = ResolveRelTarget(dDir, r.GetAttribute("Target")); });
                }
                foreach (XmlElement anchor in ChildElems(dDoc.DocumentElement)) {
                    string ak = anchor.LocalName;
                    if (ak != "twoCellAnchor" && ak != "oneCellAnchor" && ak != "absoluteAnchor") continue;
                    double left, top, w, h;
                    int sc, sr, ec, er;
                    double sco, sro, eco, ero;
                    if (ak == "twoCellAnchor") {
                        XmlElement f = ChildElem(anchor, "from");
                        XmlElement t = ChildElem(anchor, "to");
                        if (f == null || t == null) continue;
                        sc = AnchorInt(f, "col"); sr = AnchorInt(f, "row");
                        sco = AnchorInt(f, "colOff") / 12700.0; sro = AnchorInt(f, "rowOff") / 12700.0;
                        ec = AnchorInt(t, "col"); er = AnchorInt(t, "row");
                        eco = AnchorInt(t, "colOff") / 12700.0; ero = AnchorInt(t, "rowOff") / 12700.0;
                        left = ctx.Grid.ColLeft(sc) + sco;
                        top = ctx.Grid.RowTop(sr) + sro;
                        w = ctx.Grid.ColLeft(ec) + eco - left;
                        h = ctx.Grid.RowTop(er) + ero - top;
                    } else if (ak == "oneCellAnchor") {
                        XmlElement f = ChildElem(anchor, "from");
                        XmlElement ext = ChildElem(anchor, "ext");
                        if (f == null || ext == null) continue;
                        sc = AnchorInt(f, "col"); sr = AnchorInt(f, "row");
                        sco = AnchorInt(f, "colOff") / 12700.0; sro = AnchorInt(f, "rowOff") / 12700.0;
                        left = ctx.Grid.ColLeft(sc) + sco;
                        top = ctx.Grid.RowTop(sr) + sro;
                        w = AttrD(ext, "cx", 0) / 12700.0;
                        h = AttrD(ext, "cy", 0) / 12700.0;
                    } else {
                        XmlElement pos = ChildElem(anchor, "pos");
                        XmlElement ext = ChildElem(anchor, "ext");
                        if (pos == null || ext == null) continue;
                        left = AttrD(pos, "x", 0) / 12700.0;
                        top = AttrD(pos, "y", 0) / 12700.0;
                        w = AttrD(ext, "cx", 0) / 12700.0;
                        h = AttrD(ext, "cy", 0) / 12700.0;
                    }
                    foreach (XmlElement el in ChildElems(anchor)) {
                        string k = el.LocalName;
                        if (k == "sp" || k == "pic" || k == "cxnSp" || k == "grpSp" || k == "graphicFrame") {
                            EmitShape(ctx, el, ak, left, top, w, h, "", sb, ak != "twoCellAnchor", anchor);
                        }
                    }
                }
            }
            if (sb.Length == 0) return "";
            StringBuilder outSb = new StringBuilder();
            outSb.Append("[図形・画像]\r\n");
            outSb.Append("図形ID,名前,種類,オートシェイプ種別,重なり順,表示状態,親グループID,アンカー種別,開始セル,開始列ずれpt,開始行ずれpt,終了セル,終了列ずれpt,終了行ずれpt,左pt,上pt,幅pt,高さpt,回転角度,反転,吹き出し先端X_pt,吹き出し先端Y_pt,吹き出し先端セル,テキスト,取り消し線,文字色,フォント,フォントサイズ,太字,塗りつぶし色,枠線色,枠線種別,コネクタ始点接続,コネクタ終点接続,コネクタ矢印,画像参照先,代替テキスト\r\n");
            outSb.Append(sb.ToString());
            outSb.Append("\r\n");
            return outSb.ToString();
        } catch {
            return "";
        }
    }

    private static int AnchorInt(XmlElement parent, string localName) {
        XmlElement e = ChildElem(parent, localName);
        int v;
        if (e != null && int.TryParse(e.InnerText.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out v)) return v;
        return 0;
    }

    private static string CellAddr(int col0, int row0) {
        return ColIndexToLetter(col0 + 1) + (row0 + 1).ToString(CultureInfo.InvariantCulture);
    }

    private static XmlElement GetShapeXfrm(XmlElement el) {
        string k = el.LocalName;
        if (k == "grpSp") {
            XmlElement gp = ChildElem(el, "grpSpPr");
            return ChildElem(gp, "xfrm");
        }
        if (k == "graphicFrame") return ChildElem(el, "xfrm");
        XmlElement sp = ChildElem(el, "spPr");
        return ChildElem(sp, "xfrm");
    }

    private static XmlElement GetCNvPr(XmlElement el) {
        return ChildElems(el).Where(c => c.LocalName.StartsWith("nv")).Select(c => ChildElem(c, "cNvPr")).FirstOrDefault(c => c != null);
    }

    private static void EmitShape(ShapeCtx ctx, XmlElement el, string anchorKind, double left, double top, double w, double h, string parentId, StringBuilder sb, bool computeCells, XmlElement anchor) {
        ctx.Z++;
        string kind = el.LocalName;
        XmlElement cnv = GetCNvPr(el);
        XmlElement xfrm = GetShapeXfrm(el);
        XmlElement spPr = kind == "grpSp" ? ChildElem(el, "grpSpPr") : ChildElem(el, "spPr");
        XmlElement geom = ChildElem(spPr, "prstGeom");
        string prst = geom != null ? geom.GetAttribute("prst") : "";

        string typ;
        if (kind == "cxnSp") typ = "コネクタ";
        else if (kind == "pic") typ = "画像";
        else if (kind == "grpSp") typ = "グループ";
        else if (kind == "graphicFrame") typ = "グラフ等";
        else {
            XmlElement cn = ChildElem(el, "nvSpPr") != null ? ChildElem(ChildElem(el, "nvSpPr"), "cNvSpPr") : null;
            typ = AttrTrue(cn, "txBox") ? "テキストボックス" : "オートシェイプ";
        }

        double rot = xfrm != null ? AttrD(xfrm, "rot", 0) / 60000.0 : 0;
        bool fh = AttrTrue(xfrm, "flipH");
        bool fv = AttrTrue(xfrm, "flipV");
        string flip = (fh && fv) ? "水平・垂直" : fh ? "水平" : fv ? "垂直" : "";

        // セル位置
        int sc, sr, ec, er;
        double sco, sro, eco, ero;
        if (!computeCells && anchor != null) {
            XmlElement f = ChildElem(anchor, "from");
            XmlElement t = ChildElem(anchor, "to");
            sc = AnchorInt(f, "col"); sr = AnchorInt(f, "row");
            sco = AnchorInt(f, "colOff") / 12700.0; sro = AnchorInt(f, "rowOff") / 12700.0;
            ec = AnchorInt(t, "col"); er = AnchorInt(t, "row");
            eco = AnchorInt(t, "colOff") / 12700.0; ero = AnchorInt(t, "rowOff") / 12700.0;
        } else {
            ctx.Grid.LocateCol(left, out sc, out sco);
            ctx.Grid.LocateRow(top, out sr, out sro);
            ctx.Grid.LocateCol(left + w, out ec, out eco);
            ctx.Grid.LocateRow(top + h, out er, out ero);
        }

        // テキスト
        string text = "";
        string strike = "なし";
        string fontColor = "", fontName = "", fontSize = "", bold = "";
        XmlElement txBody = ChildElem(el, "txBody");
        if (txBody != null && kind != "grpSp") {
            List<string> paras = new List<string>();
            List<XmlElement[]> runs = new List<XmlElement[]>();
            foreach (XmlElement p in ChildElems(txBody).Where(c => c.LocalName == "p")) {
                XmlElement pPr = ChildElem(p, "pPr");
                XmlElement defRPr = ChildElem(pPr, "defRPr");
                StringBuilder psb = new StringBuilder();
                foreach (XmlElement r in ChildElems(p).Where(c => c.LocalName == "r" || c.LocalName == "fld")) {
                    XmlElement t = ChildElem(r, "t");
                    string txt = t != null ? t.InnerText : "";
                    psb.Append(txt);
                    if (txt.Length > 0) runs.Add(new XmlElement[] { ChildElem(r, "rPr"), defRPr });
                }
                paras.Add(psb.ToString());
            }
            while (paras.Count > 0 && paras[paras.Count - 1].Length == 0) paras.RemoveAt(paras.Count - 1);
            text = string.Join("\n", paras.ToArray());
            if (runs.Count > 0) {
                List<bool> flags = runs.Select(pair => {
                    XmlElement rpr = pair[0];
                    XmlElement def = pair[1];
                    string v = (rpr != null && rpr.HasAttribute("strike")) ? rpr.GetAttribute("strike") : null;
                    if (v == null && def != null && def.HasAttribute("strike")) v = def.GetAttribute("strike");
                    return v == "sngStrike" || v == "dblStrike";
                }).ToList();
                strike = flags.All(x => x) ? "あり" : (flags.Any(x => x) ? "一部あり" : "なし");
                XmlElement src = runs.Select(pair => pair[0] != null ? pair[0] : pair[1]).FirstOrDefault(x => x != null);
                if (src != null) {
                    fontColor = ShapeColorLabel(ResolveDrawingFillColor(ChildElem(src, "solidFill"), ctx.ThemeColors));
                    XmlElement ea = ChildElem(src, "ea");
                    XmlElement la = ChildElem(src, "latin");
                    XmlElement fe = ea != null ? ea : la;
                    fontName = fe != null ? fe.GetAttribute("typeface") : "";
                    fontSize = src.HasAttribute("sz") ? (AttrD(src, "sz", 0) / 100.0).ToString("0.##", CultureInfo.InvariantCulture) : "";
                    bold = AttrTrue(src, "b") ? "あり" : "なし";
                } else if (text.Length > 0) {
                    bold = "なし";
                }
            }
        }

        // 吹き出し先端
        string tipX = "", tipY = "", tipCell = "";
        double tipXv, tipYv;
        if (TryCalloutTip(prst, geom, left, top, w, h, fh, fv, rot, out tipXv, out tipYv)) {
            int tc, tr;
            double dummy;
            ctx.Grid.LocateCol(tipXv, out tc, out dummy);
            ctx.Grid.LocateRow(tipYv, out tr, out dummy);
            tipX = FmtPt(tipXv);
            tipY = FmtPt(tipYv);
            tipCell = CellAddr(tc, tr);
        }

        // 塗りつぶし・枠線
        string fill = "";
        if (spPr != null && kind != "grpSp") {
            if (ChildElem(spPr, "noFill") != null) fill = "なし";
            else if (ChildElem(spPr, "solidFill") != null) fill = ShapeColorLabel(ResolveDrawingFillColor(ChildElem(spPr, "solidFill"), ctx.ThemeColors));
        }
        string lineColor = "", lineStyle = "";
        XmlElement lnEl = (spPr != null && kind != "grpSp") ? ChildElem(spPr, "ln") : null;
        if (lnEl != null) {
            if (ChildElem(lnEl, "noFill") != null) { lineColor = "なし"; lineStyle = "なし"; }
            else {
                lineColor = ShapeColorLabel(ResolveDrawingFillColor(ChildElem(lnEl, "solidFill"), ctx.ThemeColors));
                XmlElement pd = ChildElem(lnEl, "prstDash");
                lineStyle = pd != null ? pd.GetAttribute("val") : "solid";
            }
        }

        string connStart = "", connEnd = "", arrows = "";
        if (kind == "cxnSp") {
            XmlElement nv = ChildElem(el, "nvCxnSpPr");
            XmlElement cc = ChildElem(nv, "cNvCxnSpPr");
            XmlElement st = ChildElem(cc, "stCxn");
            XmlElement en = ChildElem(cc, "endCxn");
            connStart = st != null ? st.GetAttribute("id") : "";
            connEnd = en != null ? en.GetAttribute("id") : "";
            if (lnEl != null) {
                List<string> ap = new List<string>();
                XmlElement he = ChildElem(lnEl, "headEnd");
                XmlElement te = ChildElem(lnEl, "tailEnd");
                if (he != null && he.GetAttribute("type") != "" && he.GetAttribute("type") != "none") ap.Add("始点:" + he.GetAttribute("type"));
                if (te != null && te.GetAttribute("type") != "" && te.GetAttribute("type") != "none") ap.Add("終点:" + te.GetAttribute("type"));
                arrows = string.Join(" / ", ap.ToArray());
            }
        }

        string img = "", alt = "";
        if (kind == "pic") {
            XmlElement bf = ChildElem(el, "blipFill");
            XmlElement blip = ChildElem(bf, "blip");
            string embed = blip != null ? blip.GetAttribute("embed", "http://schemas.openxmlformats.org/officeDocument/2006/relationships") : "";
            string target;
            if (!string.IsNullOrEmpty(embed) && ctx.MediaRels.TryGetValue(embed, out target)) img = target;
        }
        alt = cnv != null ? cnv.GetAttribute("descr") : "";

        StringBuilder rb = new StringBuilder();
        AppendCsvField(rb, cnv != null ? cnv.GetAttribute("id") : ""); rb.Append(',');
        AppendCsvField(rb, cnv != null ? cnv.GetAttribute("name") : ""); rb.Append(',');
        AppendCsvField(rb, typ); rb.Append(',');
        AppendCsvField(rb, prst); rb.Append(',');
        rb.Append(ctx.Z.ToString(CultureInfo.InvariantCulture)).Append(',');
        rb.Append(AttrTrue(cnv, "hidden") ? "非表示" : "表示").Append(',');
        AppendCsvField(rb, parentId); rb.Append(',');
        rb.Append(anchorKind).Append(',');
        rb.Append(CellAddr(sc, sr)).Append(',');
        rb.Append(FmtPt(sco)).Append(',');
        rb.Append(FmtPt(sro)).Append(',');
        rb.Append(CellAddr(ec, er)).Append(',');
        rb.Append(FmtPt(eco)).Append(',');
        rb.Append(FmtPt(ero)).Append(',');
        rb.Append(FmtPt(left)).Append(',');
        rb.Append(FmtPt(top)).Append(',');
        rb.Append(FmtPt(w)).Append(',');
        rb.Append(FmtPt(h)).Append(',');
        rb.Append(rot == 0 ? "0" : FmtPt(rot)).Append(',');
        rb.Append(flip).Append(',');
        rb.Append(tipX).Append(',');
        rb.Append(tipY).Append(',');
        rb.Append(tipCell).Append(',');
        AppendCsvField(rb, text); rb.Append(',');
        rb.Append(strike).Append(',');
        AppendCsvField(rb, fontColor); rb.Append(',');
        AppendCsvField(rb, fontName); rb.Append(',');
        rb.Append(fontSize).Append(',');
        rb.Append(bold).Append(',');
        AppendCsvField(rb, fill); rb.Append(',');
        AppendCsvField(rb, lineColor); rb.Append(',');
        AppendCsvField(rb, lineStyle); rb.Append(',');
        rb.Append(connStart).Append(',');
        rb.Append(connEnd).Append(',');
        AppendCsvField(rb, arrows); rb.Append(',');
        AppendCsvField(rb, img); rb.Append(',');
        AppendCsvField(rb, alt);
        rb.Append("\r\n");
        sb.Append(rb.ToString());

        if (kind == "grpSp" && xfrm != null) {
            XmlElement chOff = ChildElem(xfrm, "chOff");
            XmlElement chExt = ChildElem(xfrm, "chExt");
            double cox = AttrD(chOff, "x", 0) / 12700.0;
            double coy = AttrD(chOff, "y", 0) / 12700.0;
            double cw = AttrD(chExt, "cx", 0) / 12700.0;
            double chh = AttrD(chExt, "cy", 0) / 12700.0;
            double sx = cw != 0 ? w / cw : 1;
            double sy = chh != 0 ? h / chh : 1;
            string gid = cnv != null ? cnv.GetAttribute("id") : "";
            foreach (XmlElement c in ChildElems(el).Where(c => c.LocalName == "sp" || c.LocalName == "pic" || c.LocalName == "cxnSp" || c.LocalName == "grpSp")) {
                XmlElement cxf = GetShapeXfrm(c);
                XmlElement o = ChildElem(cxf, "off");
                XmlElement e = ChildElem(cxf, "ext");
                double cl = left + (AttrD(o, "x", 0) / 12700.0 - cox) * sx;
                double ct = top + (AttrD(o, "y", 0) / 12700.0 - coy) * sy;
                double cwid = AttrD(e, "cx", 0) / 12700.0 * sx;
                double chgt = AttrD(e, "cy", 0) / 12700.0 * sy;
                EmitShape(ctx, c, anchorKind, cl, ct, cwid, chgt, gid, sb, true, null);
            }
        }
    }

    private static Dictionary<string, double> ReadAdj(XmlElement geom) {
        Dictionary<string, double> m = new Dictionary<string, double>();
        if (geom == null) return m;
        XmlElement av = ChildElem(geom, "avLst");
        foreach (XmlElement g in ChildElems(av).Where(c => c.LocalName == "gd")) {
            string fm = g.GetAttribute("fmla").Trim();
            if (fm.StartsWith("val ")) {
                double v;
                if (double.TryParse(fm.Substring(4).Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out v)) m[g.GetAttribute("name")] = v;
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
            // 線吹き出し: 末尾の番号で最後の (adjY, adjX) を決める
            string baseName = prst;
            int iy, ix;
            double dy, dx;
            if (baseName.EndsWith("Callout1") || baseName == "callout1") { iy = 3; ix = 4; dy = 18750; dx = -8333; }
            else if (baseName.EndsWith("Callout2") || baseName == "callout2") { iy = 5; ix = 6; dy = 18750; dx = -16667; }
            else if (baseName.EndsWith("Callout3") || baseName == "callout3") { iy = 7; ix = 8; dy = 18750; dx = -16667; }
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
    private static string LookupPresetColor(string val) {
        if (string.IsNullOrEmpty(val)) return null;
        switch (val.ToLowerInvariant()) {
            case "black": return "#000000";
            case "white": return "#FFFFFF";
            case "red": return "#FF0000";
            case "green": return "#008000";
            case "lime": return "#00FF00";
            case "blue": return "#0000FF";
            case "yellow": return "#FFFF00";
            case "cyan": case "aqua": return "#00FFFF";
            case "magenta": case "fuchsia": return "#FF00FF";
            case "gray": case "grey": return "#808080";
            case "dkgray": case "darkgray": return "#A9A9A9";
            case "ltgray": case "lightgray": return "#D3D3D3";
            case "silver": return "#C0C0C0";
            case "orange": return "#FFA500";
            case "purple": return "#800080";
            case "navy": return "#000080";
            case "teal": return "#008080";
            case "maroon": return "#800000";
            case "olive": return "#808000";
            case "gold": return "#FFD700";
            case "pink": return "#FFC0CB";
            case "brown": return "#A52A2A";
            default: return null;
        }
    }


    // ===== グラフ (chart) の読み取り =====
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
            case "surfaceChart": return "等高線グラフ";
            case "surface3DChart": return "等高線グラフ（3D）";
            case "stockChart": return "株価チャート";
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
        List<string> parts = new List<string>();
        foreach (XmlElement t in titleEl.SelectNodes(".//*").Cast<XmlNode>().OfType<XmlElement>().Where(e => e.LocalName == "t")) {
            parts.Add(t.InnerText);
        }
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

    private static void AppendChartRow(StringBuilder sb, string[] fields) {
        for (int i = 0; i < fields.Length; i++) {
            if (i > 0) sb.Append(',');
            AppendCsvField(sb, fields[i]);
        }
        sb.Append("\r\n");
    }

    private static string BuildChartSection(
        ZipArchive zip, string sheetPath,
        Dictionary<string, string> sheetRelMap,
        Dictionary<int, ColMeta> colMetaMap, Dictionary<int, RowData> rowDataMap,
        string defaultColWidth, string defaultRowHeight
    ) {
        try {
            XmlDocument shDoc = ReadZipXml(zip, sheetPath);
            if (shDoc == null || shDoc.DocumentElement == null) return "";
            List<string> drawingPaths = shDoc.DocumentElement.SelectNodes(".//*").Cast<XmlNode>().OfType<XmlElement>()
                .Where(e => e.LocalName == "drawing")
                .Select(e => e.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"))
                .Where(id => !string.IsNullOrEmpty(id) && sheetRelMap.ContainsKey(id))
                .Select(id => sheetRelMap[id])
                .ToList();
            if (drawingPaths.Count == 0) return "";

            ShapeGrid grid = new ShapeGrid();
            grid.Cols = colMetaMap;
            grid.Rows = rowDataMap;
            double d;
            grid.DefColW = double.TryParse(defaultColWidth, NumberStyles.Float, CultureInfo.InvariantCulture, out d) ? d : 8.38;
            grid.DefRowH = double.TryParse(defaultRowHeight, NumberStyles.Float, CultureInfo.InvariantCulture, out d) ? d : 13.5;

            StringBuilder sb = new StringBuilder();
            foreach (string dPath in drawingPaths) {
                XmlDocument dDoc = ReadZipXml(zip, dPath);
                if (dDoc == null || dDoc.DocumentElement == null) continue;
                int slash = dPath.LastIndexOf('/');
                string dDir = slash >= 0 ? dPath.Substring(0, slash) : "";
                string dFile = slash >= 0 ? dPath.Substring(slash + 1) : dPath;
                string dRels = (dDir.Length > 0 ? dDir + "/" : "") + "_rels/" + dFile + ".rels";
                Dictionary<string, string> dRelMap = new Dictionary<string, string>();
                XmlDocument drDoc = ReadZipXml(zip, dRels);
                if (drDoc != null && drDoc.DocumentElement != null) {
                    foreach (XmlElement r in ChildElems(drDoc.DocumentElement).Where(r => r.LocalName == "Relationship")) {
                        dRelMap[r.GetAttribute("Id")] = ResolveRelTarget(dDir, r.GetAttribute("Target"));
                    }
                }
                foreach (XmlElement anchor in ChildElems(dDoc.DocumentElement)) {
                    string ak = anchor.LocalName;
                    if (ak != "twoCellAnchor" && ak != "oneCellAnchor" && ak != "absoluteAnchor") continue;
                    List<XmlElement> frames = ChildElems(anchor).Where(e => e.LocalName == "graphicFrame").ToList();
                    foreach (XmlElement grp in ChildElems(anchor).Where(e => e.LocalName == "grpSp")) {
                        frames.AddRange(grp.SelectNodes(".//*").Cast<XmlNode>().OfType<XmlElement>().Where(e => e.LocalName == "graphicFrame"));
                    }
                    foreach (XmlElement frame in frames) {
                        XmlElement chartRef = DescElem(frame, "chart");
                        if (chartRef == null) continue;
                        string rid = chartRef.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                        if (string.IsNullOrEmpty(rid) || !dRelMap.ContainsKey(rid)) continue;
                        XmlDocument cDoc = ReadZipXml(zip, dRelMap[rid]);
                        if (cDoc == null || cDoc.DocumentElement == null) continue;

                        double left = 0, top = 0, w = 0, h = 0;
                        int sc = 0, sr = 0, ec = 0, er = 0;
                        double off;
                        if (ak == "twoCellAnchor") {
                            XmlElement f = ChildElem(anchor, "from");
                            XmlElement t = ChildElem(anchor, "to");
                            if (f == null || t == null) continue;
                            sc = AnchorInt(f, "col"); sr = AnchorInt(f, "row");
                            ec = AnchorInt(t, "col"); er = AnchorInt(t, "row");
                            left = grid.ColLeft(sc) + AnchorInt(f, "colOff") / 12700.0;
                            top = grid.RowTop(sr) + AnchorInt(f, "rowOff") / 12700.0;
                            w = grid.ColLeft(ec) + AnchorInt(t, "colOff") / 12700.0 - left;
                            h = grid.RowTop(er) + AnchorInt(t, "rowOff") / 12700.0 - top;
                        } else if (ak == "oneCellAnchor") {
                            XmlElement f = ChildElem(anchor, "from");
                            XmlElement ext = ChildElem(anchor, "ext");
                            if (f == null || ext == null) continue;
                            sc = AnchorInt(f, "col"); sr = AnchorInt(f, "row");
                            left = grid.ColLeft(sc) + AnchorInt(f, "colOff") / 12700.0;
                            top = grid.RowTop(sr) + AnchorInt(f, "rowOff") / 12700.0;
                            w = AttrD(ext, "cx", 0) / 12700.0;
                            h = AttrD(ext, "cy", 0) / 12700.0;
                            grid.LocateCol(left + w, out ec, out off);
                            grid.LocateRow(top + h, out er, out off);
                        } else {
                            XmlElement pos = ChildElem(anchor, "pos");
                            XmlElement ext = ChildElem(anchor, "ext");
                            if (pos == null || ext == null) continue;
                            left = AttrD(pos, "x", 0) / 12700.0;
                            top = AttrD(pos, "y", 0) / 12700.0;
                            w = AttrD(ext, "cx", 0) / 12700.0;
                            h = AttrD(ext, "cy", 0) / 12700.0;
                            grid.LocateCol(left, out sc, out off);
                            grid.LocateRow(top, out sr, out off);
                            grid.LocateCol(left + w, out ec, out off);
                            grid.LocateRow(top + h, out er, out off);
                        }
                        bool inGroup = frame.ParentNode != null && frame.ParentNode.LocalName == "grpSp";
                        if (inGroup) {
                            // グループ内のグラフはアンカーのセルではなく、グループ変換後の位置で表す
                            grid.LocateCol(left, out sc, out off);
                            grid.LocateRow(top, out sr, out off);
                        }

                        XmlElement cnv = GetCNvPr(frame);
                        string chartId = cnv != null ? cnv.GetAttribute("id") : "";
                        string chartName = cnv != null ? cnv.GetAttribute("name") : "";

                        XmlElement chart = ChildElem(cDoc.DocumentElement, "chart");
                        if (chart == null) chart = DescElem(cDoc.DocumentElement, "chart");
                        string title = chart != null ? ChartTitleText(ChildElem(chart, "title")) : "";
                        string legend = "";
                        XmlElement leg = chart != null ? ChildElem(chart, "legend") : null;
                        if (leg != null) {
                            XmlElement lp = ChildElem(leg, "legendPos");
                            legend = LegendPosLabel(lp != null && lp.HasAttribute("val") ? lp.GetAttribute("val") : "r");
                        }
                        XmlElement plot = chart != null ? ChildElem(chart, "plotArea") : null;
                        List<XmlElement> types = ChildElems(plot).Where(e => e.LocalName.EndsWith("Chart")).ToList();
                        List<string> typeNames = new List<string>();
                        foreach (XmlElement te in types) {
                            string lab = ChartTypeLabel(te);
                            if (!typeNames.Contains(lab)) typeNames.Add(lab);
                        }
                        string kind = string.Join("+", typeNames.ToArray());

                        string xt = "", yt = "";
                        List<XmlElement> axes = ChildElems(plot).Where(e => e.LocalName == "catAx" || e.LocalName == "valAx" || e.LocalName == "dateAx" || e.LocalName == "serAx").ToList();
                        bool xyAll = types.Count > 0 && types.All(e => e.LocalName == "scatterChart" || e.LocalName == "bubbleChart");
                        if (xyAll) {
                            List<XmlElement> vaxes = axes.Where(e => e.LocalName == "valAx").ToList();
                            if (vaxes.Count >= 1) xt = ChartTitleText(ChildElem(vaxes[0], "title"));
                            if (vaxes.Count >= 2) yt = ChartTitleText(ChildElem(vaxes[1], "title"));
                        } else {
                            foreach (XmlElement ax in axes) {
                                if (ax.LocalName == "catAx" || ax.LocalName == "dateAx") xt = ChartTitleText(ChildElem(ax, "title"));
                                else if (ax.LocalName == "valAx" && string.IsNullOrEmpty(yt)) yt = ChartTitleText(ChildElem(ax, "title"));
                            }
                        }

                        string[] head = new string[] {
                            chartId, chartName, kind, title, legend, xt, yt, ak,
                            CellAddr(sc, sr), CellAddr(ec, er),
                            FmtPt(left), FmtPt(top), FmtPt(w), FmtPt(h)
                        };

                        int serNo = 0;
                        int serCount = 0;
                        foreach (XmlElement te in types) serCount += ChildElems(te).Count(e => e.LocalName == "ser");
                        if (serCount == 0) {
                            List<string> empty = new List<string>(head);
                            empty.AddRange(new string[] { "", "", "", "", "", "", "", "" });
                            AppendChartRow(sb, empty.ToArray());
                            continue;
                        }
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
                                    catRef = ChartFormula(xh);
                                    valRef = ChartFormula(yh);
                                    catVals = ChartCacheJoined(xh);
                                    valVals = ChartCacheJoined(yh);
                                    note = te.LocalName == "bubbleChart" ? "バブルチャート: カテゴリ参照=X値参照, 値参照=Y値参照" : "散布図: カテゴリ参照=X値参照, 値参照=Y値参照";
                                } else {
                                    XmlElement ch = ChildElem(ser, "cat");
                                    XmlElement vh = ChildElem(ser, "val");
                                    catRef = ChartFormula(ch);
                                    valRef = ChartFormula(vh);
                                    catVals = ChartCacheJoined(ch);
                                    valVals = ChartCacheJoined(vh);
                                }
                                bool noCache = (catRef.Length > 0 && catVals.Length == 0) || (valRef.Length > 0 && valVals.Length == 0);
                                if (noCache) note = note.Length > 0 ? note + " / キャッシュ値なし" : "キャッシュ値なし";
                                List<string> row = new List<string>(head);
                                row.AddRange(new string[] {
                                    serNo.ToString(CultureInfo.InvariantCulture), serName, serNameRef,
                                    catRef, valRef, catVals, valVals, note
                                });
                                AppendChartRow(sb, row.ToArray());
                            }
                        }
                    }
                }
            }
            if (sb.Length == 0) return "";
            StringBuilder outSb = new StringBuilder();
            outSb.Append("[グラフ]\r\n");
            outSb.Append("グラフID,グラフ名,種類,タイトル,凡例位置,X軸タイトル,Y軸タイトル,アンカー種別,開始セル,終了セル,左pt,上pt,幅pt,高さpt,系列番号,系列名,系列名参照,カテゴリ参照,値参照,カテゴリ値一覧,データ値一覧,データソース補足\r\n");
            outSb.Append(sb.ToString());
            outSb.Append("\r\n");
            return outSb.ToString();
        } catch {
            return "";
        }
    }

}
"@
$fastRefAsms = [System.AppDomain]::CurrentDomain.GetAssemblies() |
    Where-Object { -not $_.IsDynamic -and -not [string]::IsNullOrEmpty($_.Location) -and $_.Location -match '(System\.IO\.Compression|System\.Xml|System\.Windows\.Forms)' } |
    Select-Object -ExpandProperty Location -Unique
Add-Type -TypeDefinition $fastXlsxCs -Language CSharp -ReferencedAssemblies $fastRefAsms

# ===== 軽量txt出力（デザイン・条件付き書式を除外し、値・数式・取り消し線のみ） =====
$v10LightTxtCs = @"
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

// excel_to_csv_v10 の軽量txt出力用（値・数式・取り消し線のみ）
public class V10LightCell {
    public int Row;
    public int Col;
    public string Address = "";
    public string Value = "";
    public string Formula = "";
    public string Strike = "";
    public string ForeColor = "";
    public string BackColor = "";
    public string Bold = "";
}

public class V10LightSheet {
    public string Name = "";
    public bool Hidden;
    public List<V10LightCell> Cells = new List<V10LightCell>();
}

public class V10LightBook {
    public List<V10LightSheet> Sheets = new List<V10LightSheet>();
    public int HiddenSkipped;
}

public static class V10LightEngine {
    private class SstItem {
        public string Text = "";
        public List<int> RunStrikes; // 0 = 継承, 1 = あり, 2 = なし
        public List<int> RunBolds;
        public List<string> RunColors;
        public List<int> RunLengths;
    }
    private class XfInfo {
        public int FontId;
        public int FillId;
        public bool IsDate;
    }
    private class SharedMaster {
        public string Formula;
        public int Row;
        public int Col;
    }
    private class RawCell {
        public V10LightCell Cell;
        public string SharedSi;
        public bool SharedHasText;
    }

    private class FontStyleLite {
        public bool Strike;
        public bool Bold;
        public string Color;
    }
    private class StylePack {
        public List<FontStyleLite> Fonts = new List<FontStyleLite>();
        public List<string> Fills = new List<string>();
        public List<XfInfo> Xfs = new List<XfInfo>();
        public List<string> Indexed = new List<string>();
        public string[] Theme = new string[12];
    }
    private class RunPack {
        public List<int> Strikes;
        public List<int> Bolds;
        public List<string> Colors;
        public void Add(int strike, int bold, string color) {
            if (Strikes == null) { Strikes = new List<int>(); Bolds = new List<int>(); Colors = new List<string>(); }
            Strikes.Add(strike);
            Bolds.Add(bold);
            Colors.Add(color);
        }
    }

    private static string ApplyTintLite(string hex, double tint) {
        if (string.IsNullOrEmpty(hex) || hex.Length != 7 || tint == 0.0) return hex;
        int r = Convert.ToInt32(hex.Substring(1, 2), 16);
        int g = Convert.ToInt32(hex.Substring(3, 2), 16);
        int b = Convert.ToInt32(hex.Substring(5, 2), 16);
        if (tint < 0) {
            double f = 1.0 + tint;
            r = (int)Math.Round(r * f);
            g = (int)Math.Round(g * f);
            b = (int)Math.Round(b * f);
        } else {
            r = (int)Math.Round(r * (1.0 - tint) + 255.0 * tint);
            g = (int)Math.Round(g * (1.0 - tint) + 255.0 * tint);
            b = (int)Math.Round(b * (1.0 - tint) + 255.0 * tint);
        }
        if (r < 0) r = 0; else if (r > 255) r = 255;
        if (g < 0) g = 0; else if (g > 255) g = 255;
        if (b < 0) b = 0; else if (b > 255) b = 255;
        return string.Format("#{0:X2}{1:X2}{2:X2}", r, g, b);
    }

    private static string IndexedHexLite(int index, List<string> custom) {
        if (index == 64 || index == 65 || index < 0) return null;
        if (custom != null && index < custom.Count && !string.IsNullOrEmpty(custom[index])) return custom[index];
        switch (index) {
            case 0: return "#000000";
            case 1: return "#FFFFFF";
            case 2: return "#FF0000";
            case 3: return "#00FF00";
            case 4: return "#0000FF";
            case 5: return "#FFFF00";
            case 6: return "#FF00FF";
            case 7: return "#00FFFF";
            case 8: return "#000000";
            case 9: return "#FFFFFF";
            case 10: return "#FF0000";
            case 11: return "#00FF00";
            case 12: return "#0000FF";
            case 13: return "#FFFF00";
            case 14: return "#FF00FF";
            case 15: return "#00FFFF";
            case 16: return "#800000";
            case 17: return "#008000";
            case 18: return "#000080";
            case 19: return "#808000";
            case 20: return "#800080";
            case 21: return "#008080";
            case 22: return "#C0C0C0";
            case 23: return "#808080";
            case 24: return "#9999FF";
            case 25: return "#993366";
            case 26: return "#FFFFCC";
            case 27: return "#CCFFFF";
            case 28: return "#660066";
            case 29: return "#FF8080";
            case 30: return "#0066CC";
            case 31: return "#CCCCFF";
            case 32: return "#000080";
            case 33: return "#FF00FF";
            case 34: return "#FFFF00";
            case 35: return "#00FFFF";
            case 36: return "#800080";
            case 37: return "#800000";
            case 38: return "#008080";
            case 39: return "#0000FF";
            case 40: return "#00CCFF";
            case 41: return "#CCFFFF";
            case 42: return "#CCFFCC";
            case 43: return "#FFFF99";
            case 44: return "#99CCFF";
            case 45: return "#FF99CC";
            case 46: return "#CC99FF";
            case 47: return "#FFCC99";
            case 48: return "#3366FF";
            case 49: return "#33CCCC";
            case 50: return "#99CC00";
            case 51: return "#FFCC00";
            case 52: return "#FF9900";
            case 53: return "#FF6600";
            case 54: return "#666699";
            case 55: return "#969696";
            case 56: return "#003366";
            case 57: return "#339966";
            case 58: return "#003300";
            case 59: return "#333300";
            case 60: return "#993300";
            case 61: return "#993366";
            case 62: return "#333399";
            case 63: return "#333333";
            default: return null;
        }
    }

    private static string ResolveColorLite(XmlReader xr, StylePack pack, bool fontColor) {
        string auto = xr.GetAttribute("auto");
        if (auto == "1" || auto == "true") return null;
        string rgb = xr.GetAttribute("rgb");
        string hex = null;
        string themeAttr = xr.GetAttribute("theme");
        if (!string.IsNullOrEmpty(rgb)) {
            if (rgb.Length == 8) hex = "#" + rgb.Substring(2, 6).ToUpperInvariant();
            else if (rgb.Length == 6) hex = "#" + rgb.ToUpperInvariant();
        } else if (!string.IsNullOrEmpty(themeAttr)) {
            int tIdx = -1;
            if (int.TryParse(themeAttr, out tIdx) && pack.Theme != null && tIdx >= 0 && tIdx < pack.Theme.Length) {
                hex = pack.Theme[tIdx];
            }
            string tintAttr0 = xr.GetAttribute("tint");
            double tint0 = 0.0;
            bool hasTint = !string.IsNullOrEmpty(tintAttr0) && double.TryParse(tintAttr0, NumberStyles.Float, CultureInfo.InvariantCulture, out tint0) && tint0 != 0.0;
            if (fontColor && tIdx == 1 && !hasTint) return null;
        } else {
            string idxAttr = xr.GetAttribute("indexed");
            if (!string.IsNullOrEmpty(idxAttr)) {
                int idx;
                if (int.TryParse(idxAttr, out idx)) hex = IndexedHexLite(idx, pack.Indexed);
            }
        }
        if (hex != null) {
            string tintAttr = xr.GetAttribute("tint");
            if (!string.IsNullOrEmpty(tintAttr)) {
                double tintVal;
                if (double.TryParse(tintAttr, NumberStyles.Float, CultureInfo.InvariantCulture, out tintVal)) {
                    hex = ApplyTintLite(hex, tintVal);
                }
            }
        }
        return hex;
    }

    private static string[] ReadThemeLite(ZipArchive zip) {
        string[] themeColors = new string[12];
        XmlDocument themeDoc = LoadXml(zip, "xl/theme/theme1.xml");
        if (themeDoc == null || themeDoc.DocumentElement == null) return themeColors;
        XmlNamespaceManager nsmT = new XmlNamespaceManager(themeDoc.NameTable);
        nsmT.AddNamespace("a", "http://schemas.openxmlformats.org/drawingml/2006/main");
        XmlNode clrScheme = themeDoc.SelectSingleNode("//a:clrScheme", nsmT);
        if (clrScheme == null) return themeColors;
        string[] tagOrder = new string[] { "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink" };
        for (int ti = 0; ti < tagOrder.Length; ti++) {
            XmlNode node = clrScheme.SelectSingleNode("a:" + tagOrder[ti], nsmT);
            if (node == null) continue;
            XmlElement srgb = node.SelectSingleNode("a:srgbClr", nsmT) as XmlElement;
            if (srgb != null) {
                themeColors[ti] = "#" + srgb.GetAttribute("val").ToUpperInvariant();
            } else {
                XmlElement sys = node.SelectSingleNode("a:sysClr", nsmT) as XmlElement;
                if (sys != null && sys.HasAttribute("lastClr")) {
                    themeColors[ti] = "#" + sys.GetAttribute("lastClr").ToUpperInvariant();
                }
            }
        }
        return themeColors;
    }

    private static string RgbAttrToHex(string rgb) {
        if (string.IsNullOrEmpty(rgb)) return null;
        if (rgb.Length == 8) return "#" + rgb.Substring(2, 6).ToUpperInvariant();
        if (rgb.Length == 6) return "#" + rgb.ToUpperInvariant();
        return null;
    }

    private static string BoldLabelLite(bool cellBold, List<int> runBolds) {
        if (runBolds == null || runBolds.Count == 0) return cellBold ? "あり" : "";
        bool any = false, all = true;
        foreach (int rb in runBolds) {
            bool eff = (rb == 1) || (rb == 0 && cellBold);
            if (eff) any = true; else all = false;
        }
        if (any && all) return "あり";
        if (any) return "一部あり";
        return "";
    }

    private static string ColorLabelLite(string cellColor, List<string> runColors) {
        if (runColors == null || runColors.Count == 0) return cellColor == null ? "" : cellColor;
        List<string> distinct = new List<string>();
        foreach (string rc in runColors) {
            string eff = rc != null ? rc : cellColor;
            if (string.IsNullOrEmpty(eff)) continue;
            if (!distinct.Contains(eff)) distinct.Add(eff);
        }
        if (distinct.Count == 0) return "";
        if (distinct.Count == 1) return distinct[0];
        return string.Join(", ", distinct.ToArray());
    }
    private static StylePack ReadStylesLite(ZipArchive zip) {
        StylePack pack = new StylePack();
        pack.Theme = ReadThemeLite(zip);
        ZipArchiveEntry e = FindEntry(zip, "xl/styles.xml");
        if (e == null) return pack;
        Dictionary<int, string> custom = new Dictionary<int, string>();
        using (Stream st = e.Open())
        using (XmlReader xr = XmlReader.Create(st, ReaderSettings())) {
            string section = "";
            bool inFont = false;
            FontStyleLite curFont = null;
            bool inFill = false;
            string patternType = "";
            string fg = null;
            string bg = null;
            string grad = null;
            bool inGradient = false;
            bool inIndexed = false;
            while (xr.Read()) {
                if (xr.NodeType == XmlNodeType.Element) {
                    string ln = xr.LocalName;
                    if (ln == "numFmts" || ln == "fonts" || ln == "fills" || ln == "cellXfs" || ln == "colors") { section = ln; continue; }
                    if (ln == "borders" || ln == "cellStyleXfs" || ln == "dxfs" || ln == "tableStyles") { section = ""; continue; }
                    if (section == "numFmts" && ln == "numFmt") {
                        int id;
                        if (int.TryParse(xr.GetAttribute("numFmtId"), out id)) custom[id] = xr.GetAttribute("formatCode") ?? "";
                    } else if (section == "colors" && ln == "indexedColors") {
                        inIndexed = !xr.IsEmptyElement;
                    } else if (section == "colors" && inIndexed && ln == "rgbColor") {
                        pack.Indexed.Add(RgbAttrToHex(xr.GetAttribute("rgb")));
                    } else if (section == "fonts" && ln == "font") {
                        curFont = new FontStyleLite();
                        if (xr.IsEmptyElement) pack.Fonts.Add(curFont);
                        else inFont = true;
                    } else if (section == "fonts" && inFont && ln == "strike") {
                        curFont.Strike = IsOn(xr);
                    } else if (section == "fonts" && inFont && ln == "b") {
                        curFont.Bold = IsOn(xr);
                    } else if (section == "fonts" && inFont && ln == "color") {
                        curFont.Color = ResolveColorLite(xr, pack, true);
                    } else if (section == "fills" && ln == "fill") {
                        inFill = !xr.IsEmptyElement;
                        patternType = "";
                        fg = null;
                        bg = null;
                        grad = null;
                        inGradient = false;
                        if (xr.IsEmptyElement) pack.Fills.Add(null);
                    } else if (section == "fills" && inFill && ln == "patternFill") {
                        patternType = xr.GetAttribute("patternType") ?? "";
                    } else if (section == "fills" && inFill && ln == "gradientFill") {
                        inGradient = !xr.IsEmptyElement;
                    } else if (section == "fills" && inFill && ln == "fgColor") {
                        fg = ResolveColorLite(xr, pack, false);
                    } else if (section == "fills" && inFill && ln == "bgColor") {
                        bg = ResolveColorLite(xr, pack, false);
                    } else if (section == "fills" && inFill && inGradient && ln == "color" && grad == null) {
                        grad = ResolveColorLite(xr, pack, false);
                    } else if (section == "cellXfs" && ln == "xf") {
                        XfInfo x = new XfInfo();
                        int fid = 0, flid = 0, nid = 0;
                        if (int.TryParse(xr.GetAttribute("fontId"), out fid)) x.FontId = fid;
                        if (int.TryParse(xr.GetAttribute("fillId"), out flid)) x.FillId = flid;
                        int.TryParse(xr.GetAttribute("numFmtId"), out nid);
                        string code;
                        if (!custom.TryGetValue(nid, out code)) code = null;
                        x.IsDate = IsDateFmt(nid, code);
                        pack.Xfs.Add(x);
                    }
                } else if (xr.NodeType == XmlNodeType.EndElement) {
                    string ln = xr.LocalName;
                    if (ln == "font" && inFont) { pack.Fonts.Add(curFont); inFont = false; }
                    else if (ln == "fill" && inFill) {
                        string use = null;
                        if (!string.IsNullOrEmpty(patternType) && patternType != "none" && patternType != "gray125") {
                            use = fg != null ? fg : bg;
                        } else if (string.IsNullOrEmpty(patternType) && grad != null) {
                            use = grad;
                        }
                        pack.Fills.Add(use);
                        inFill = false;
                    } else if (ln == "indexedColors") inIndexed = false;
                    else if (ln == "gradientFill") inGradient = false;
                    else if (ln == section) section = "";
                }
            }
        }
        return pack;
    }

    private static readonly Regex RxLiteral = new Regex("\"[^\"]*\"", RegexOptions.Compiled);
    private static readonly Regex RxBracket = new Regex("\\[[^\\]]*\\]", RegexOptions.Compiled);
    private static readonly Regex RxEscape = new Regex("\\\\.", RegexOptions.Compiled);
    private static readonly Regex RxDateChar = new Regex("[yYmMdDhHsS]", RegexOptions.Compiled);
    private static readonly Regex RxNumOnly = new Regex("^[#0?,.%\\s]*$", RegexOptions.Compiled);

    public static V10LightBook ReadBook(string path, bool includeHidden, bool skipHiddenRow) {
        V10LightBook book = new V10LightBook();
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
            StylePack pack = ReadStylesLite(zip);
            List<SstItem> sst = ReadSharedStrings(zip, pack);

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
                V10LightSheet sheet = new V10LightSheet();
                sheet.Name = name;
                sheet.Hidden = hidden;
                ReadSheet(zip, target, sst, pack, date1904, skipHiddenRow, sheet);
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

    private static List<SstItem> ReadSharedStrings(ZipArchive zip, StylePack pack) {
        List<SstItem> list = new List<SstItem>();
        ZipArchiveEntry e = FindEntry(zip, "xl/sharedStrings.xml");
        if (e == null) return list;
        using (Stream st = e.Open())
        using (XmlReader xr = XmlReader.Create(st, ReaderSettings())) {
            SstItem cur = null;
            bool inRun = false, inRPr = false, inRPh = false, inT = false;
            bool runHasRPr = false;
            bool? runStrike = null;
            bool? runBold = null;
            string runColor = null;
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
                            runBold = null;
                            runColor = null;
                            runHasRPr = false;
                            runText.Length = 0;
                        } else if (ln == "rPr") { runHasRPr = true; if (!xr.IsEmptyElement) inRPr = true; }
                        else if (inRPr && ln == "strike") { runStrike = IsOn(xr); }
                        else if (inRPr && ln == "b") { runBold = IsOn(xr); }
                        else if (inRPr && ln == "color") { runColor = ResolveColorLite(xr, pack, true); }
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
                        if (cur.RunStrikes == null) { cur.RunStrikes = new List<int>(); cur.RunBolds = new List<int>(); cur.RunColors = new List<string>(); cur.RunLengths = new List<int>(); }
                        if (runText.Length > 0) {
                            cur.RunStrikes.Add(RunCode(runHasRPr, runStrike));
                            cur.RunBolds.Add(RunCode(runHasRPr, runBold));
                            cur.RunColors.Add(runColor);
                            cur.RunLengths.Add(runText.Length);
                        }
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

    // run の取り消し線: 0 = 指定なし（セルのフォントを継承）, 1 = あり, 2 = なし
    // rPr があり strike 要素が無い run は、Excel 上では取り消し線なしとして表示される
    private static int RunCode(bool hasRPr, bool? strike) {
        if (strike.HasValue) return strike.Value ? 1 : 2;
        return hasRPr ? 2 : 0;
    }

    private static string StrikeLabel(bool cellStrike, List<int> runStrikes) {
        if (runStrikes == null || runStrikes.Count == 0) return cellStrike ? "あり" : "";
        bool any = false, all = true;
        foreach (int rs in runStrikes) {
            bool eff = (rs == 1) || (rs == 0 && cellStrike);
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

    private static void ReadSheet(ZipArchive zip, string entryName, List<SstItem> sst, StylePack pack, bool date1904, bool skipHiddenRow, V10LightSheet sheet) {
        List<XfInfo> xfs = pack.Xfs;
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
            bool curRowHidden = false;
            StringBuilder fSb = new StringBuilder(), vSb = new StringBuilder(), isSb = new StringBuilder(), runSb = new StringBuilder();
            string fType = "", fSi = "";
            bool fSeen = false;
            List<int> isRuns = null;
            List<int> isBolds = null;
            List<string> isColors = null;
            bool isRunHasRPr = false;
            bool? isRunStrike = null;
            bool? isRunBold = null;
            string isRunColor = null;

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
                            string hAttr = xr.GetAttribute("hidden");
                            curRowHidden = (hAttr == "1" || hAttr == "true");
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
                            isRuns = null; isBolds = null; isColors = null; isRunStrike = null; isRunBold = null; isRunColor = null;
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
                        else if (ln == "r") { inIsRun = !xr.IsEmptyElement; isRunStrike = null; isRunBold = null; isRunColor = null; isRunHasRPr = false; runSb.Length = 0; }
                        else if (ln == "rPr") { isRunHasRPr = true; if (!xr.IsEmptyElement) inIsRPr = true; }
                        else if (inIsRPr && ln == "strike") { isRunStrike = IsOn(xr); }
                        else if (inIsRPr && ln == "b") { isRunBold = IsOn(xr); }
                        else if (inIsRPr && ln == "color") { isRunColor = ResolveColorLite(xr, pack, true); }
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
                                if (isRuns == null) { isRuns = new List<int>(); isBolds = new List<int>(); isColors = new List<string>(); }
                                isRuns.Add(RunCode(isRunHasRPr, isRunStrike));
                                isBolds.Add(RunCode(isRunHasRPr, isRunBold));
                                isColors.Add(isRunColor);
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
                            bool cellBold = false;
                            string cellColor = null;
                            string cellFill = null;
                            if (xf != null && xf.FontId >= 0 && xf.FontId < pack.Fonts.Count) {
                                FontStyleLite fi = pack.Fonts[xf.FontId];
                                cellStrike = fi.Strike;
                                cellBold = fi.Bold;
                                cellColor = fi.Color;
                            }
                            if (xf != null && xf.FillId >= 0 && xf.FillId < pack.Fills.Count) cellFill = pack.Fills[xf.FillId];

                            string vText = vSb.ToString();
                            string disp = "";
                            List<int> runs = null;
                            List<int> bolds = null;
                            List<string> colors = null;
                            if (cType == "s") {
                                int idx;
                                if (int.TryParse(vText, out idx) && idx >= 0 && idx < sst.Count) {
                                    disp = sst[idx].Text;
                                    runs = sst[idx].RunStrikes;
                                    bolds = sst[idx].RunBolds;
                                    colors = sst[idx].RunColors;
                                }
                            } else if (cType == "inlineStr") {
                                disp = isSb.ToString();
                                runs = isRuns;
                                bolds = isBolds;
                                colors = isColors;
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

                            if (skipHiddenRow && curRowHidden) continue;
                            string fText = fSb.ToString();
                            bool hasFormula = fSeen;
                            if (string.IsNullOrEmpty(disp.Trim()) && !hasFormula) continue;

                            V10LightCell cell = new V10LightCell();
                            cell.Row = row;
                            cell.Col = col;
                            cell.Address = ColLetter(col) + row.ToString(CultureInfo.InvariantCulture);
                            cell.Value = disp;
                            cell.Strike = StrikeLabel(cellStrike, runs);
                            cell.Bold = BoldLabelLite(cellBold, bolds);
                            cell.ForeColor = ColorLabelLite(cellColor, colors);
                            cell.BackColor = cellFill == null ? "" : cellFill;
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
        sheet.Cells.Sort(delegate(V10LightCell a, V10LightCell b) {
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
    public static string BuildCsv(V10LightBook book, string fileLabel) {
        StringBuilder sb = new StringBuilder(65536);
        sb.Append("ファイル,シート,シート状態,アドレス,行番号,列番号,表示値,数式,取り消し線,文字色,背景色,太字\r\n");
        foreach (V10LightSheet sh in book.Sheets) {
            foreach (V10LightCell c in sh.Cells) {
                sb.Append(CsvField(fileLabel)).Append(',');
                sb.Append(CsvField(sh.Name)).Append(',');
                sb.Append(sh.Hidden ? "非表示" : "").Append(',');
                sb.Append(c.Address).Append(',');
                sb.Append(c.Row.ToString(CultureInfo.InvariantCulture)).Append(',');
                sb.Append(c.Col.ToString(CultureInfo.InvariantCulture)).Append(',');
                sb.Append(CsvField(c.Value)).Append(',');
                sb.Append(CsvField(c.Formula)).Append(',');
                sb.Append(c.Strike).Append(',');
                sb.Append(CsvField(c.ForeColor)).Append(',');
                sb.Append(CsvField(c.BackColor)).Append(',');
                sb.Append(c.Bold).Append("\r\n");
            }
        }
        return sb.ToString();
    }

    public static int CountCells(V10LightBook book) {
        int n = 0;
        foreach (V10LightSheet sh in book.Sheets) n += sh.Cells.Count;
        return n;
    }

    // v10 の txt と同じシート見出しに続けて、軽量のセル一覧だけを書き出す
    public static string BuildSheetBlock(string relPath, V10LightSheet sh) {
        StringBuilder sb = new StringBuilder(4096);
        sb.Append("【").Append(relPath).Append("】【").Append(sh.Name).Append("】");
        if (sh.Hidden) sb.Append(" [非表示シート]");
        sb.Append("\r\n");
        sb.Append("[セル一覧（軽量）]\r\n");
        sb.Append("アドレス,表示値,数式,取り消し線,文字色,背景色,太字\r\n");
        foreach (V10LightCell c in sh.Cells) {
            sb.Append(c.Address).Append(',');
            sb.Append(CsvField(c.Value)).Append(',');
            sb.Append(CsvField(c.Formula)).Append(',');
            sb.Append(c.Strike).Append(',');
            sb.Append(CsvField(c.ForeColor)).Append(',');
            sb.Append(CsvField(c.BackColor)).Append(',');
            sb.Append(c.Bold).Append("\r\n");
        }
        sb.Append("\r\n");
        return sb.ToString();
    }
}
"@
Add-Type -TypeDefinition $v10LightTxtCs -Language CSharp -ReferencedAssemblies $fastRefAsms

# ===== 埋め込み画像 PDF 出力（NotebookLM 向け・しおり付き）: System.Drawing を使うため解析クラスとは別の Add-Type =====
$excelImgPdfCs = @"
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
// ===================== PDF 1.4 しおり付き multi-up 出力 (NotebookLM 向け) =====================
public class ExcelImgPdfOptions {
    public string PaperSize = "A2";
    public string Orientation = "横";
    public int Cols = 2;
    public int Rows = 2;
    public int MaxPages = 50;
    public double MaxSizeMB = 150;
    public int MaxWidthPx = 0;
    public int JpegQuality = 80;

    public ExcelImgPdfOptions() { }

    public ExcelImgPdfOptions Clone() {
        ExcelImgPdfOptions o = new ExcelImgPdfOptions();
        o.PaperSize = PaperSize;
        o.Orientation = Orientation;
        o.Cols = Cols;
        o.Rows = Rows;
        o.MaxPages = MaxPages;
        o.MaxSizeMB = MaxSizeMB;
        o.MaxWidthPx = MaxWidthPx;
        o.JpegQuality = JpegQuality;
        return o;
    }
}

public class ExcelImgItem {
    public byte[] Jpeg;
    public int Width;
    public int Height;
    public double TimeSec;
    public int Seq;
    public string Label;

    public ExcelImgItem() { }

    public ExcelImgItem(byte[] jpeg, int width, int height, double timeSec, int seq, string label) {
        Jpeg = jpeg;
        Width = width;
        Height = height;
        TimeSec = timeSec;
        Seq = seq;
        Label = label;
    }

    // Excel 埋め込み画像用
    public string ImgId;
    public string SourceFile;
    public string SheetName;
    public string ShapeId;
    public string ShapeName;
    public string CellRange;
    public string AltText;
    public string MediaPath;
    public string PdfFileName;
    public int PdfPage;

    // 画像の上に重なった図形
    public int OverlayShapeCount;
    public string OverlaySummary = "";
    public string CaptureMode = "元画像";
    public string WorkbookPath = "";
    public double BoxL, BoxT, BoxW, BoxH;
    public double UnionL, UnionT, UnionR, UnionB;
    public int JpegQuality = 80;
    public int MaxWidthPx = 0;
    public List<ExcelOverlayShape> Overlays = new List<ExcelOverlayShape>();
}

public class ExcelImgPdfWriter {
    private static readonly Encoding Latin1 = Encoding.GetEncoding(28591);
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

    public static string FormatTime(double sec) {
        int total = (int)Math.Floor(sec + 1e-6);
        int hh = total / 3600;
        int mm = (total % 3600) / 60;
        int ss = total % 60;
        return hh.ToString("00", CultureInfo.InvariantCulture) + ":" + mm.ToString("00", CultureInfo.InvariantCulture) + ":" + ss.ToString("00", CultureInfo.InvariantCulture);
    }

    public static string SeqText(int seq) {
        return "#" + (seq < 10000 ? seq.ToString("0000", CultureInfo.InvariantCulture) : seq.ToString(CultureInfo.InvariantCulture));
    }

    // サムネイル下の検索可能な ASCII キャプション: IMG-0001 | B5:H20
    public static string FrameCaption(ExcelImgItem f) {
        string s = f.ImgId == null ? "" : f.ImgId;
        if (!string.IsNullOrEmpty(f.CellRange)) s += " | " + ToAscii(f.CellRange);
        if (f.OverlayShapeCount > 0) s += " | overlay:" + f.OverlayShapeCount.ToString(CultureInfo.InvariantCulture) + " " + ToAscii(f.CaptureMode == "COM完全再現" ? "COM" : (f.CaptureMode == "C#合成" ? "C#" : "raw"));
        return s;
    }

    // しおり（子）: IMG-0001 | <relPath> | <sheetName> (<cellRange>)
    public static string BookmarkTitle(ExcelImgItem f) {
        string s = (f.ImgId == null ? "" : f.ImgId) + " | " + (f.SourceFile == null ? "" : f.SourceFile) + " | " + (f.SheetName == null ? "" : f.SheetName);
        if (!string.IsNullOrEmpty(f.CellRange)) s += " (" + f.CellRange + ")";
        if (f.OverlayShapeCount > 0) {
            s += " | 重なり図形" + f.OverlayShapeCount.ToString(CultureInfo.InvariantCulture) + ": " + (f.OverlaySummary ?? "");
            s += " | 合成方式: " + (f.CaptureMode ?? "");
        }
        return s;
    }

    private static string ToAscii(string s) {
        StringBuilder sb = new StringBuilder();
        foreach (char c in s) {
            if (c >= 32 && c < 127) sb.Append(c);
            else sb.Append('_');
        }
        return sb.ToString();
    }

    private static string EscapePdfText(string s) {
        return s.Replace("\\", "\\\\").Replace("(", "\\(").Replace(")", "\\)");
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

    // ---- JPEG 情報 (SOF マーカーから幅・高さ・成分数を読む) ----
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

    private class PlacedFrame {
        public ExcelImgItem Frame;
        public double X;
        public double Top;
    }

    private class PdfPage {
        public int Index;
        public List<PlacedFrame> Frames = new List<PlacedFrame>();
        public string Content;
        public string HeaderText;
    }

    private static List<PdfPage> LayoutPages(List<ExcelImgItem> frames, double pageW, double pageH, int cols, int rows, string docTitle) {
        List<PdfPage> pages = new List<PdfPage>();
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

        for (int start = 0; start < frames.Count; start += perPage) {
            PdfPage pg = new PdfPage();
            pg.Index = pages.Count + 1;
            int end = Math.Min(frames.Count, start + perPage);
            StringBuilder cs = new StringBuilder();
            for (int k = start; k < end; k++) {
                int idx = k - start;
                int r = idx / cols;
                int c = idx % cols;
                double cellX = margin + c * (cellW + gap);
                double cellTop = gridTop - r * (cellH + gap);
                double cellBottom = cellTop - cellH;
                ExcelImgItem f = frames[k];
                double iw = f.Width > 0 ? f.Width : 16;
                double ih = f.Height > 0 ? f.Height : 9;
                double scale = Math.Min(cellW / iw, thumbH / ih);
                double dw = iw * scale;
                double dh = ih * scale;
                double x = cellX + (cellW - dw) / 2.0;
                double y = cellBottom + captionH + (thumbH - dh) / 2.0;
                // 画像
                cs.Append("q\n");
                cs.Append(N(dw) + " 0 0 " + N(dh) + " " + N(x) + " " + N(y) + " cm\n");
                cs.Append("/Im" + (k + 1).ToString(CultureInfo.InvariantCulture) + " Do\n");
                cs.Append("Q\n");
                // 細い枠線
                cs.Append("q\n0.6 G 0.6 w\n");
                cs.Append(N(x) + " " + N(y) + " " + N(dw) + " " + N(dh) + " re S\n");
                cs.Append("Q\n");
                // 検索可能なキャプション
                string cap = FrameCaption(f);
                double capW = cap.Length * captionSize * 0.52;
                double capX = cellX + Math.Max(0, (cellW - capW) / 2.0);
                double capY = cellBottom + captionH - captionSize * 1.15;
                cs.Append("BT\n/F1 " + N(captionSize) + " Tf\n0 0 0 rg\n");
                cs.Append(N(capX) + " " + N(capY) + " Td\n(" + EscapePdfText(cap) + ") Tj\nET\n");
                PlacedFrame pf = new PlacedFrame();
                pf.Frame = f;
                pf.X = x;
                pf.Top = y + dh;
                pg.Frames.Add(pf);
            }
            string first = frames[start].ImgId;
            string last = frames[end - 1].ImgId;
            string header = "Page " + pg.Index.ToString(CultureInfo.InvariantCulture) + " | " + first + " - " + last;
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

    // 1つの PDF を組み立ててバイト列で返す (pages は全体ページの一部)
    private static byte[] BuildPdf(List<PdfPage> pages, List<ExcelImgItem> allFrames, double pageW, double pageH, string docTitle) {
        // オブジェクト番号の割り当て
        // 1: Catalog, 2: Pages, 3: Outlines, 4: Font
        int next = 5;
        int[] pageObj = new int[pages.Count];
        int[] contentObj = new int[pages.Count];
        Dictionary<ExcelImgItem, int> imageObj = new Dictionary<ExcelImgItem, int>();
        List<ExcelImgItem> images = new List<ExcelImgItem>();
        for (int i = 0; i < pages.Count; i++) {
            pageObj[i] = next++;
            contentObj[i] = next++;
            foreach (PlacedFrame pf in pages[i].Frames) {
                if (!imageObj.ContainsKey(pf.Frame)) {
                    imageObj[pf.Frame] = next++;
                    images.Add(pf.Frame);
                }
            }
        }
        int outlinesRoot = 3;
        int[] parentObj = new int[pages.Count];
        List<int[]> childObjs = new List<int[]>();
        for (int i = 0; i < pages.Count; i++) {
            parentObj[i] = next++;
            int[] ch = new int[pages[i].Frames.Count];
            for (int j = 0; j < ch.Length; j++) ch[j] = next++;
            childObjs.Add(ch);
        }
        int totalObjs = next - 1;
        long[] offsets = new long[totalObjs + 1];
        MemoryStream ms = new MemoryStream();
        WriteAscii(ms, "%PDF-1.4\n%\xE2\xE3\xCF\xD3\n");

        // Catalog
        offsets[1] = ms.Position;
        WriteAscii(ms, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /Outlines 3 0 R /PageMode /UseOutlines >>\nendobj\n");
        // Pages
        offsets[2] = ms.Position;
        StringBuilder kids = new StringBuilder();
        for (int i = 0; i < pages.Count; i++) kids.Append(pageObj[i].ToString(CultureInfo.InvariantCulture) + " 0 R ");
        WriteAscii(ms, "2 0 obj\n<< /Type /Pages /Kids [" + kids.ToString().Trim() + "] /Count " + pages.Count.ToString(CultureInfo.InvariantCulture) + " >>\nendobj\n");
        // Outlines root
        offsets[outlinesRoot] = ms.Position;
        int visible = 0;
        for (int i = 0; i < pages.Count; i++) visible += 1 + pages[i].Frames.Count;
        string rootDict;
        if (pages.Count > 0) {
            rootDict = "<< /Type /Outlines /First " + parentObj[0].ToString(CultureInfo.InvariantCulture) + " 0 R /Last " + parentObj[pages.Count - 1].ToString(CultureInfo.InvariantCulture) + " 0 R /Count " + visible.ToString(CultureInfo.InvariantCulture) + " >>";
        } else {
            rootDict = "<< /Type /Outlines /Count 0 >>";
        }
        WriteAscii(ms, "3 0 obj\n" + rootDict + "\nendobj\n");
        // Font
        offsets[4] = ms.Position;
        WriteAscii(ms, "4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>\nendobj\n");

        // Pages + contents
        for (int i = 0; i < pages.Count; i++) {
            PdfPage pg = pages[i];
            StringBuilder xobj = new StringBuilder();
            foreach (PlacedFrame pf in pg.Frames) {
                string name = ImageName(pf.Frame, allFrames);
                xobj.Append("/" + name + " " + imageObj[pf.Frame].ToString(CultureInfo.InvariantCulture) + " 0 R ");
            }
            offsets[pageObj[i]] = ms.Position;
            WriteAscii(ms, pageObj[i].ToString(CultureInfo.InvariantCulture) + " 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 " + N(pageW) + " " + N(pageH) + "] /Resources << /Font << /F1 4 0 R >> /XObject << " + xobj.ToString().Trim() + " >> /ProcSet [/PDF /Text /ImageC] >> /Contents " + contentObj[i].ToString(CultureInfo.InvariantCulture) + " 0 R >>\nendobj\n");
            byte[] contentBytes = Latin1.GetBytes(pg.Content);
            offsets[contentObj[i]] = ms.Position;
            WriteAscii(ms, contentObj[i].ToString(CultureInfo.InvariantCulture) + " 0 obj\n<< /Length " + contentBytes.Length.ToString(CultureInfo.InvariantCulture) + " >>\nstream\n");
            ms.Write(contentBytes, 0, contentBytes.Length);
            WriteAscii(ms, "\nendstream\nendobj\n");
        }

        // Images
        foreach (ExcelImgItem f in images) {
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

        // Outline items
        for (int i = 0; i < pages.Count; i++) {
            PdfPage pg = pages[i];
            string first = pg.Frames.Count > 0 ? pg.Frames[0].Frame.ImgId : "";
            string last = pg.Frames.Count > 0 ? pg.Frames[pg.Frames.Count - 1].Frame.ImgId : "";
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
                PlacedFrame pf = pg.Frames[j];
                StringBuilder cd = new StringBuilder();
                cd.Append("<< /Title " + ToUtf16Hex(BookmarkTitle(pf.Frame)) + " /Parent " + parentObj[i].ToString(CultureInfo.InvariantCulture) + " 0 R");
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

    private static string ImageName(ExcelImgItem f, List<ExcelImgItem> all) {
        int idx = all.IndexOf(f);
        return "Im" + (idx + 1).ToString(CultureInfo.InvariantCulture);
    }

    // Content stream refers to /Im<k+1> by global frame index. Ensure layout uses same naming.
    // LayoutPages currently names by global index k+1 where k is index in frames list. Good if allFrames == frames.

    public static List<string> WritePdfFiles(string outputDir, string baseName, List<ExcelImgItem> frames, ExcelImgPdfOptions opt, string docTitle) {
        List<string> written = new List<string>();
        if (frames == null || frames.Count == 0) return written;
        if (opt == null) opt = new ExcelImgPdfOptions();
        int cols = Math.Max(1, Math.Min(10, opt.Cols));
        int rows = Math.Max(1, Math.Min(10, opt.Rows));
        double pageW, pageH;
        GetPaperSize(opt.PaperSize, opt.Orientation, out pageW, out pageH);
        List<PdfPage> pages = LayoutPages(frames, pageW, pageH, cols, rows, docTitle);

        long maxBytes = opt.MaxSizeMB > 0 ? (long)(opt.MaxSizeMB * 1024.0 * 1024.0) : 0;
        int maxPages = opt.MaxPages > 0 ? opt.MaxPages : 0;

        List<List<PdfPage>> parts = new List<List<PdfPage>>();
        List<PdfPage> current = new List<PdfPage>();
        foreach (PdfPage pg in pages) {
            if (current.Count > 0) {
                bool split = false;
                if (maxPages > 0 && current.Count >= maxPages) split = true;
                if (!split && maxBytes > 0) {
                    List<PdfPage> trial = new List<PdfPage>(current);
                    trial.Add(pg);
                    byte[] tb = BuildPdf(trial, frames, pageW, pageH, docTitle);
                    if (tb.Length > maxBytes) split = true;
                }
                if (split) {
                    parts.Add(current);
                    current = new List<PdfPage>();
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
            string path = Path.Combine(outputDir, name);
            // 分割した場合も、各 PDF 内のページ番号は 1 から振り直す
            List<PdfPage> partPages = parts[i];
            for (int j = 0; j < partPages.Count; j++) {
                PdfPage pg = partPages[j];
                int localNo = j + 1;
                if (pg.Index != localNo) {
                    string oldHeader = pg.HeaderText;
                    string newHeader = oldHeader.Replace("Page " + pg.Index.ToString(CultureInfo.InvariantCulture) + " | ", "Page " + localNo.ToString(CultureInfo.InvariantCulture) + " | ");
                    pg.Content = pg.Content.Replace("(" + EscapePdfText(oldHeader) + ") Tj", "(" + EscapePdfText(newHeader) + ") Tj");
                    pg.HeaderText = newHeader;
                    pg.Index = localNo;
                }
            }
            byte[] data = BuildPdf(partPages, frames, pageW, pageH, docTitle);
            File.WriteAllBytes(path, data);
            written.Add(path);
            foreach (PdfPage pgw in partPages) {
                foreach (PlacedFrame pfw in pgw.Frames) {
                    pfw.Frame.PdfFileName = name;
                    pfw.Frame.PdfPage = pgw.Index;
                }
            }
        }
        return written;
    }

    // ヘッドレス／Windows 検証用：画像ファイル群から PDF を作る
    public static string[] WritePdfFromImageFiles(string[] imagePaths, double[] times, string outputDir, string baseName, string paperSize, string orientation, int cols, int rows, int maxPages, double maxSizeMB, int jpegQuality, int maxWidthPx) {
        List<ExcelImgItem> frames = new List<ExcelImgItem>();
        for (int i = 0; i < imagePaths.Length; i++) {
            using (Bitmap bmp = new Bitmap(imagePaths[i])) {
                double t = (times != null && i < times.Length) ? times[i] : i;
                frames.Add(MakePdfFrame(bmp, t, i + 1, null, jpegQuality, maxWidthPx));
            }
        }
        ExcelImgPdfOptions opt = new ExcelImgPdfOptions();
        opt.PaperSize = paperSize;
        opt.Orientation = orientation;
        opt.Cols = cols;
        opt.Rows = rows;
        opt.MaxPages = maxPages;
        opt.MaxSizeMB = maxSizeMB;
        opt.JpegQuality = jpegQuality;
        opt.MaxWidthPx = maxWidthPx;
        return WritePdfFiles(outputDir, baseName, frames, opt, baseName).ToArray();
    }

    // ヘッドレス／Windows 検証用：メモリ上の Bitmap から PDF を作る
    public static string[] WritePdfFromBitmaps(Bitmap[] bitmaps, double[] times, string outputDir, string baseName, string paperSize, string orientation, int cols, int rows, int maxPages, double maxSizeMB, int jpegQuality, int maxWidthPx) {
        List<ExcelImgItem> frames = new List<ExcelImgItem>();
        for (int i = 0; i < bitmaps.Length; i++) {
            double t = (times != null && i < times.Length) ? times[i] : i;
            frames.Add(MakePdfFrame(bitmaps[i], t, i + 1, null, jpegQuality, maxWidthPx));
        }
        ExcelImgPdfOptions opt = new ExcelImgPdfOptions();
        opt.PaperSize = paperSize;
        opt.Orientation = orientation;
        opt.Cols = cols;
        opt.Rows = rows;
        opt.MaxPages = maxPages;
        opt.MaxSizeMB = maxSizeMB;
        opt.JpegQuality = jpegQuality;
        opt.MaxWidthPx = maxWidthPx;
        return WritePdfFiles(outputDir, baseName, frames, opt, baseName).ToArray();
    }

    private static ImageCodecInfo jpegCodecCache = null;
    private static ImageCodecInfo GetJpegCodec() {
        if (jpegCodecCache != null) return jpegCodecCache;
        foreach (ImageCodecInfo c in ImageCodecInfo.GetImageEncoders()) {
            if (c.MimeType == "image/jpeg") { jpegCodecCache = c; break; }
        }
        return jpegCodecCache;
    }

    public static Bitmap ResizeForOutput(Bitmap src, int maxWidthPx) {
        if (maxWidthPx <= 0 || src.Width <= maxWidthPx) return null;
        int w = maxWidthPx;
        int h = Math.Max(1, (int)Math.Round(src.Height * (double)maxWidthPx / src.Width));
        Bitmap dst = new Bitmap(w, h, PixelFormat.Format24bppRgb);
        using (Graphics g = Graphics.FromImage(dst)) {
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.SmoothingMode = SmoothingMode.HighQuality;
            g.DrawImage(src, new Rectangle(0, 0, w, h), 0, 0, src.Width, src.Height, GraphicsUnit.Pixel);
        }
        return dst;
    }

    public static byte[] EncodeJpeg(Bitmap src, int quality) {
        if (quality < 1) quality = 1;
        if (quality > 100) quality = 100;
        using (MemoryStream ms = new MemoryStream()) {
            ImageCodecInfo codec = GetJpegCodec();
            if (codec == null) {
                src.Save(ms, ImageFormat.Jpeg);
            } else {
                using (EncoderParameters ep = new EncoderParameters(1)) {
                    ep.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, (long)quality);
                    // JPEG はアルファを扱えないため、24bpp に描き直してから保存する
                    using (Bitmap rgb = new Bitmap(src.Width, src.Height, PixelFormat.Format24bppRgb)) {
                        using (Graphics g = Graphics.FromImage(rgb)) {
                            g.Clear(Color.White);
                            g.DrawImage(src, new Rectangle(0, 0, src.Width, src.Height), 0, 0, src.Width, src.Height, GraphicsUnit.Pixel);
                        }
                        rgb.Save(ms, codec, ep);
                    }
                }
            }
            return ms.ToArray();
        }
    }

    public static ExcelImgItem MakeImgItem(Bitmap src, int jpegQuality, int maxWidthPx) {
        return MakePdfFrame(src, 0, 0, null, jpegQuality, maxWidthPx);
    }

    public static ExcelImgItem MakePdfFrame(Bitmap src, double timeSec, int seq, string label, int jpegQuality, int maxWidthPx) {
        Bitmap resized = ResizeForOutput(src, maxWidthPx);
        Bitmap use = resized != null ? resized : src;
        try {
            byte[] jpg = EncodeJpeg(use, jpegQuality);
            int w = use.Width, h = use.Height;
            int jw, jh, jc;
            if (ReadJpegInfo(jpg, out jw, out jh, out jc)) { w = jw; h = jh; }
            return new ExcelImgItem(jpg, w, h, timeSec, seq, label);
        } finally {
            if (resized != null) resized.Dispose();
        }
    }
}


// ===================== Excel 埋め込み画像 PDF 出力（NotebookLM 向け・IMG-ID 紐づけ） =====================
public class ExcelImagePdfExporter {
    private List<ExcelImgItem> items = new List<ExcelImgItem>();
    private StringBuilder log = new StringBuilder();
    private int nextId = 1;
    private int skipped = 0;
    private List<string> pdfFiles = new List<string>();
    private string indexPath = "";

    public int ImageCount { get { return items.Count; } }
    public int SkippedCount { get { return skipped; } }
    public string LogText { get { return log.ToString(); } }
    public string IndexPath { get { return indexPath; } }
    public string[] PdfFiles { get { return pdfFiles.ToArray(); } }

    public void Reset() {
        items.Clear();
        log.Length = 0;
        nextId = 1;
        skipped = 0;
        pdfFiles.Clear();
        indexPath = "";
    }

    private static string ImgIdText(int n) {
        return "IMG-" + (n < 10000 ? n.ToString("0000", CultureInfo.InvariantCulture) : n.ToString(CultureInfo.InvariantCulture));
    }

    private static List<string> ParseCsvLine(string line) {
        List<string> fields = new List<string>();
        StringBuilder cur = new StringBuilder();
        bool inQuotes = false;
        for (int i = 0; i < line.Length; i++) {
            char c = line[i];
            if (inQuotes) {
                if (c == '"') {
                    if (i + 1 < line.Length && line[i + 1] == '"') { cur.Append('"'); i++; }
                    else inQuotes = false;
                } else cur.Append(c);
            } else {
                if (c == '"') inQuotes = true;
                else if (c == ',') { fields.Add(cur.ToString()); cur.Length = 0; }
                else cur.Append(c);
            }
        }
        fields.Add(cur.ToString());
        return fields;
    }

    private static string CsvField(string s) {
        if (s == null) s = "";
        if (s.IndexOf(',') >= 0 || s.IndexOf('"') >= 0 || s.IndexOf('\n') >= 0 || s.IndexOf('\r') >= 0) {
            return "\"" + s.Replace("\"", "\"\"") + "\"";
        }
        return s;
    }

    private static string JoinCsv(List<string> fields) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < fields.Count; i++) {
            if (i > 0) sb.Append(',');
            sb.Append(CsvField(fields[i]));
        }
        return sb.ToString();
    }

    private static byte[] ReadZipEntry(string workbookPath, string mediaPath) {
        string target = mediaPath.Replace('\\', '/').TrimStart('/');
        using (ZipArchive zip = ZipFile.Open(workbookPath, ZipArchiveMode.Read)) {
            ZipArchiveEntry found = null;
            foreach (ZipArchiveEntry e in zip.Entries) {
                if (string.Equals(e.FullName.Replace('\\', '/'), target, StringComparison.OrdinalIgnoreCase)) { found = e; break; }
            }
            if (found == null) {
                string leaf = target.Substring(target.LastIndexOf('/') + 1);
                foreach (ZipArchiveEntry e in zip.Entries) {
                    string n = e.FullName.Replace('\\', '/');
                    if (n.StartsWith("xl/media/", StringComparison.OrdinalIgnoreCase) && n.EndsWith("/" + leaf, StringComparison.OrdinalIgnoreCase)) { found = e; break; }
                }
            }
            if (found == null) return null;
            using (Stream st = found.Open())
            using (MemoryStream ms = new MemoryStream()) {
                byte[] buf = new byte[65536];
                int n;
                while ((n = st.Read(buf, 0, buf.Length)) > 0) ms.Write(buf, 0, n);
                return ms.ToArray();
            }
        }
    }

    private static Bitmap LoadBitmap(byte[] data) {
        using (MemoryStream ms = new MemoryStream(data, false))
        using (Image img = Image.FromStream(ms, true, false)) {
            // EMF/WMF などのメタファイルもここでビットマップに描き直す
            Bitmap bmp = new Bitmap(Math.Max(1, img.Width), Math.Max(1, img.Height), PixelFormat.Format24bppRgb);
            using (Graphics g = Graphics.FromImage(bmp)) {
                g.Clear(Color.White);
                g.DrawImage(img, new Rectangle(0, 0, bmp.Width, bmp.Height), 0, 0, img.Width, img.Height, GraphicsUnit.Pixel);
            }
            return bmp;
        }
    }

    private static bool IsMediaRef(string s) {
        if (string.IsNullOrEmpty(s)) return false;
        string t = s.Trim().Replace('\\', '/');
        return t.IndexOf("media/", StringComparison.OrdinalIgnoreCase) >= 0;
    }

    // シート 1 枚分の出力ブロックを処理し、画像参照先を IMG-xxxx (xl/media/...) に置き換えたブロックを返す
    public string ProcessBlock(string block, string workbookPath, string relPath, string sheetName, int jpegQuality, int maxWidthPx) {
        if (string.IsNullOrEmpty(block)) return block;
        string fence = new string((char)96, 3);
        string[] lines = block.Split('\n');
        bool inShape = false;
        int colImg = -1, colId = -1, colName = -1, colStart = -1, colEnd = -1, colAlt = -1;
        List<SheetShapeRec> sheetShapes = new List<SheetShapeRec>();
        List<SheetShapeRec> finishedShapes = new List<SheetShapeRec>();
        int colKind = -1, colPreset = -1, colVis = -1, colLeft = -1, colTop = -1, colW = -1, colH = -1, colText = -1, colStrike = -1, colFill = -1, colLine = -1, colArrow = -1, colFlip = -1, colTipX = -1, colTipY = -1;
        StringBuilder outSb = new StringBuilder();
        for (int li = 0; li < lines.Length; li++) {
            string raw = lines[li];
            bool hasCr = raw.EndsWith("\r", StringComparison.Ordinal);
            string line = hasCr ? raw.Substring(0, raw.Length - 1) : raw;
            string trimmed = line.Trim();
            bool isLast = li == lines.Length - 1;
            string outLine = line;

            if (trimmed == "[図形・画像]" || trimmed == "### 図形・画像") {
                if (sheetShapes.Count > 0) { finishedShapes.AddRange(sheetShapes); sheetShapes = new List<SheetShapeRec>(); }
                inShape = true;
                colImg = -1;
            } else if (inShape && (trimmed.StartsWith("[", StringComparison.Ordinal) || trimmed.StartsWith("###", StringComparison.Ordinal) || (trimmed.StartsWith(fence, StringComparison.Ordinal) && colImg >= 0))) {
                inShape = false;
            } else if (inShape && colImg < 0 && trimmed.StartsWith("図形ID,", StringComparison.Ordinal)) {
                List<string> h = ParseCsvLine(line);
                colImg = h.IndexOf("画像参照先");
                colId = h.IndexOf("図形ID");
                colName = h.IndexOf("名前");
                colStart = h.IndexOf("開始セル");
                colEnd = h.IndexOf("終了セル");
                colAlt = h.IndexOf("代替テキスト");
                colKind = h.IndexOf("種類");
                colPreset = h.IndexOf("オートシェイプ種別");
                colVis = h.IndexOf("表示状態");
                colLeft = h.IndexOf("左pt");
                colTop = h.IndexOf("上pt");
                colW = h.IndexOf("幅pt");
                colH = h.IndexOf("高さpt");
                colText = h.IndexOf("テキスト");
                colStrike = h.IndexOf("取り消し線");
                colFill = h.IndexOf("塗りつぶし色");
                colLine = h.IndexOf("枠線色");
                colArrow = h.IndexOf("コネクタ矢印");
                colFlip = h.IndexOf("反転");
                colTipX = h.IndexOf("吹き出し先端X_pt");
                colTipY = h.IndexOf("吹き出し先端Y_pt");
            } else if (inShape && colImg >= 0 && trimmed.Length > 0) {
                List<string> f = ParseCsvLine(line);
                SheetShapeRec rec = new SheetShapeRec();
                rec.Kind = Field(f, colKind);
                rec.Preset = Field(f, colPreset);
                rec.Visible = Field(f, colVis);
                rec.Text = Field(f, colText);
                rec.Strike = Field(f, colStrike);
                rec.Fill = Field(f, colFill);
                rec.LineColor = Field(f, colLine);
                rec.Arrows = Field(f, colArrow);
                rec.Flip = Field(f, colFlip);
                rec.Media = Field(f, colImg);
                rec.L = FieldD(f, colLeft);
                rec.T = FieldD(f, colTop);
                rec.W = FieldD(f, colW);
                rec.H = FieldD(f, colH);
                rec.TipX = FieldDN(f, colTipX);
                rec.TipY = FieldDN(f, colTipY);
                sheetShapes.Add(rec);
                if (colImg < f.Count && IsMediaRef(f[colImg])) {
                    string media = f[colImg].Trim();
                    try {
                        byte[] data = ReadZipEntry(workbookPath, media);
                        if (data == null) throw new FileNotFoundException("ZIP 内に画像が見つかりません: " + media);
                        byte[] jpg;
                        int w, h;
                        using (Bitmap bmp = LoadBitmap(data)) {
                            ExcelImgItem tmp = ExcelImgPdfWriter.MakeImgItem(bmp, jpegQuality, maxWidthPx);
                            jpg = tmp.Jpeg; w = tmp.Width; h = tmp.Height;
                        }
                        ExcelImgItem item = new ExcelImgItem();
                        item.Jpeg = jpg;
                        item.Width = w;
                        item.Height = h;
                        item.ImgId = ImgIdText(nextId++);
                        item.SourceFile = relPath;
                        item.SheetName = sheetName;
                        item.ShapeId = (colId >= 0 && colId < f.Count) ? f[colId] : "";
                        item.ShapeName = (colName >= 0 && colName < f.Count) ? f[colName] : "";
                        string sc = (colStart >= 0 && colStart < f.Count) ? f[colStart].Trim() : "";
                        string ec = (colEnd >= 0 && colEnd < f.Count) ? f[colEnd].Trim() : "";
                        item.CellRange = (ec.Length > 0 && ec != sc) ? (sc.Length > 0 ? sc + ":" + ec : ec) : sc;
                        item.AltText = (colAlt >= 0 && colAlt < f.Count) ? f[colAlt] : "";
                        item.MediaPath = media;
                        item.WorkbookPath = workbookPath;
                        item.BoxL = rec.L; item.BoxT = rec.T; item.BoxW = rec.W; item.BoxH = rec.H;
                        item.JpegQuality = jpegQuality; item.MaxWidthPx = maxWidthPx;
                        item.CaptureMode = "元画像";
                        items.Add(item);
                        rec.ItemIndex = items.Count - 1;
                        f[colImg] = item.ImgId + " (" + media + ")";
                        outLine = JoinCsv(f);
                    } catch (Exception ex) {
                        skipped++;
                        log.Append("[WARN:画像PDF] " + relPath + " / " + sheetName + " / " + media + " : 画像を読み込めないためスキップしました (" + ex.Message + ")\r\n");
                    }
                }
            }
            outSb.Append(outLine);
            if (hasCr) outSb.Append('\r');
            if (!isLast) outSb.Append('\n');
        }
        finishedShapes.AddRange(sheetShapes);
        DetectOverlaps(finishedShapes);
        return outSb.ToString();
    }

    private class SheetShapeRec {
        public string Kind = "";
        public string Preset = "";
        public string Visible = "";
        public string Text = "";
        public string Strike = "";
        public string Fill = "";
        public string LineColor = "";
        public string Arrows = "";
        public string Flip = "";
        public string Media = "";
        public double L, T, W, H;
        public double TipX = double.NaN;
        public double TipY = double.NaN;
        public int ItemIndex = -1;
    }

    private static string Field(List<string> f, int col) {
        if (col < 0 || col >= f.Count) return "";
        return f[col] == null ? "" : f[col].Trim();
    }

    private static double FieldD(List<string> f, int col) {
        double v;
        if (double.TryParse(Field(f, col), NumberStyles.Float, CultureInfo.InvariantCulture, out v)) return v;
        return 0;
    }

    private static double FieldDN(List<string> f, int col) {
        double v;
        if (double.TryParse(Field(f, col), NumberStyles.Float, CultureInfo.InvariantCulture, out v)) return v;
        return double.NaN;
    }

    // 画像の矩形と図形の矩形が重なるか（1pt の許容つき。細い線は太さを最低 2pt に広げて判定）
    private static bool OverlapsImage(ExcelImgItem img, SheetShapeRec s) {
        const double tol = 1.0;
        const double minThick = 2.0;
        double sl = s.L, st = s.T, sw = Math.Abs(s.W), sh = Math.Abs(s.H);
        if (s.W < 0) sl += s.W;
        if (s.H < 0) st += s.H;
        if (sw < minThick) { sl -= (minThick - sw) / 2.0; sw = minThick; }
        if (sh < minThick) { st -= (minThick - sh) / 2.0; sh = minThick; }
        double il = img.BoxL - tol, it = img.BoxT - tol;
        double ir = img.BoxL + Math.Abs(img.BoxW) + tol, ib = img.BoxT + Math.Abs(img.BoxH) + tol;
        if (img.BoxW <= 0 || img.BoxH <= 0) return false;
        return sl < ir && il < sl + sw && st < ib && it < st + sh;
    }

    private void DetectOverlaps(List<SheetShapeRec> shapes) {
        foreach (SheetShapeRec pic in shapes) {
            if (pic.ItemIndex < 0) continue;
            ExcelImgItem img = items[pic.ItemIndex];
            List<ExcelOverlayShape> hits = new List<ExcelOverlayShape>();
            double ul = img.BoxL, ut = img.BoxT, ur = img.BoxL + img.BoxW, ub = img.BoxT + img.BoxH;
            foreach (SheetShapeRec s in shapes) {
                if (s.ItemIndex == pic.ItemIndex && s.Media.Length > 0) continue;
                if (s.Kind == "画像" || s.Kind == "グループ") continue;
                if (s.Media.Length > 0) continue;
                if (s.Visible == "非表示") continue;
                if (!OverlapsImage(img, s)) continue;
                ExcelOverlayShape o = new ExcelOverlayShape();
                o.Kind = s.Kind; o.Preset = s.Preset; o.Text = s.Text; o.Strike = s.Strike;
                o.Fill = s.Fill; o.LineColor = s.LineColor; o.Arrows = s.Arrows; o.Flip = s.Flip;
                o.L = s.L; o.T = s.T; o.W = s.W; o.H = s.H; o.TipX = s.TipX; o.TipY = s.TipY;
                hits.Add(o);
                ul = Math.Min(ul, s.L); ut = Math.Min(ut, s.T);
                ur = Math.Max(ur, s.L + Math.Abs(s.W)); ub = Math.Max(ub, s.T + Math.Abs(s.H));
                if (!double.IsNaN(s.TipX) && !double.IsNaN(s.TipY)) {
                    ul = Math.Min(ul, s.TipX); ur = Math.Max(ur, s.TipX);
                    ut = Math.Min(ut, s.TipY); ub = Math.Max(ub, s.TipY);
                }
            }
            img.Overlays = hits;
            img.OverlayShapeCount = hits.Count;
            List<string> parts = hits.Select(h => h.SummaryText()).ToList();
            img.OverlaySummary = string.Join("; ", parts.ToArray());
            img.CaptureMode = "元画像";
            img.UnionL = ul - 4; img.UnionT = ut - 4; img.UnionR = ur + 4; img.UnionB = ub + 4;
        }
    }

    public int ItemCount { get { return items.Count; } }

    public int PendingOverlayCount {
        get { return items.Count(it => it.OverlayShapeCount > 0 && it.CaptureMode == "元画像"); }
    }

    public bool NeedsComCapture(int i) {
        ExcelImgItem it = items[i];
        return it.OverlayShapeCount > 0 && it.CaptureMode == "元画像";
    }

    public string GetItemWorkbook(int i) { return items[i].WorkbookPath ?? ""; }
    public string GetItemSheet(int i) { return items[i].SheetName ?? ""; }
    public double[] GetItemUnion(int i) {
        ExcelImgItem it = items[i];
        return new double[] { it.UnionL, it.UnionT, it.UnionR, it.UnionB };
    }
    public double[] GetItemBox(int i) {
        ExcelImgItem it = items[i];
        return new double[] { it.BoxL, it.BoxT, it.BoxW, it.BoxH };
    }

    private void ReplaceJpeg(ExcelImgItem it, Bitmap bmp) {
        ExcelImgItem tmp = ExcelImgPdfWriter.MakeImgItem(bmp, it.JpegQuality, it.MaxWidthPx);
        it.Jpeg = tmp.Jpeg;
        it.Width = tmp.Width;
        it.Height = tmp.Height;
    }

    // Excel COM の CopyPicture で得た画像（切り出し済み）を採用する
    public bool SetComImage(int i, byte[] imageBytes) {
        if (imageBytes == null || imageBytes.Length == 0) return false;
        ExcelImgItem it = items[i];
        try {
            using (Bitmap bmp = LoadBitmap(imageBytes)) {
                if (bmp.Width < 2 || bmp.Height < 2) return false;
                if (IsNearlyBlank(bmp)) {
                    log.Append("[WARN:画像PDF] " + it.ImgId + " : COM の画像が白紙のため C# 合成へ切り替えます\r\n");
                    return false;
                }
                ReplaceJpeg(it, bmp);
            }
            it.CaptureMode = "COM完全再現";
            return true;
        } catch (Exception ex) {
            log.Append("[WARN:画像PDF] " + it.ImgId + " : COM の画像を取り込めませんでした (" + ex.Message + ")\r\n");
            return false;
        }
    }

    private static bool IsNearlyBlank(Bitmap bmp) {
        int stepX = Math.Max(1, bmp.Width / 200);
        int stepY = Math.Max(1, bmp.Height / 200);
        for (int y = 0; y < bmp.Height; y += stepY) {
            for (int x = 0; x < bmp.Width; x += stepX) {
                Color c = bmp.GetPixel(x, y);
                if (c.R < 235 || c.G < 235 || c.B < 235) return false;
            }
        }
        return true;
    }

    // COM で再現できなかった重なり画像を C# で合成する
    public int FinishOverlaysWithCSharp() {
        int n = 0;
        foreach (ExcelImgItem it in items) {
            if (it.OverlayShapeCount <= 0 || it.CaptureMode != "元画像") continue;
            try {
                byte[] data = ReadZipEntry(it.WorkbookPath, it.MediaPath);
                if (data == null) throw new FileNotFoundException(it.MediaPath);
                using (Bitmap src = LoadBitmap(data))
                using (Bitmap drawn = ExcelOverlayRenderer.Render(src, it.BoxL, it.BoxT, it.BoxW, it.BoxH, it.Overlays)) {
                    ReplaceJpeg(it, drawn);
                }
                it.CaptureMode = "C#合成";
                n++;
            } catch (Exception ex) {
                log.Append("[WARN:画像PDF] " + it.ImgId + " : 重なり図形の合成に失敗したため元画像のままにします (" + ex.Message + ")\r\n");
            }
        }
        return n;
    }

    public string OverlayReport() {
        int com = items.Count(it => it.CaptureMode == "COM完全再現");
        int cs = items.Count(it => it.CaptureMode == "C#合成");
        int ov = items.Count(it => it.OverlayShapeCount > 0);
        return "重なり図形あり " + ov + " 件 (COM完全再現 " + com + " / C#合成 " + cs + ")";
    }

    public string[] WriteOutputs(string outDir, string prefix, ExcelImgPdfOptions opt) {
        pdfFiles.Clear();
        if (items.Count == 0) return new string[0];
        if (opt == null) opt = new ExcelImgPdfOptions();
        string pfx = (prefix == null ? "" : prefix.Trim());
        if (pfx.Length > 0 && !pfx.EndsWith("_") && !pfx.EndsWith("-")) pfx = pfx + "_";
        string baseName = pfx + "images";
        List<string> written = ExcelImgPdfWriter.WritePdfFiles(outDir, baseName, items, opt, "");
        pdfFiles.AddRange(written);

        StringBuilder csv = new StringBuilder();
        csv.Append("画像ID,元ファイル,シート名,図形ID,図形名,位置,代替テキスト,元メディアパス,PDFファイル名,PDFページ,重なり図形数,重なり図形概要,合成方式\r\n");
        foreach (ExcelImgItem it in items) {
            csv.Append(CsvField(it.ImgId) + "," + CsvField(it.SourceFile) + "," + CsvField(it.SheetName) + "," + CsvField(it.ShapeId) + "," +
                CsvField(it.ShapeName) + "," + CsvField(it.CellRange) + "," + CsvField(it.AltText) + "," + CsvField(it.MediaPath) + "," +
                CsvField(it.PdfFileName) + "," + (it.PdfPage > 0 ? it.PdfPage.ToString(CultureInfo.InvariantCulture) : "") + "," +
                it.OverlayShapeCount.ToString(CultureInfo.InvariantCulture) + "," + CsvField(it.OverlaySummary ?? "") + "," + CsvField(string.IsNullOrEmpty(it.CaptureMode) ? "元画像" : it.CaptureMode) + "\r\n");
        }
        indexPath = Path.Combine(outDir, pfx + "images_index.csv");
        File.WriteAllText(indexPath, csv.ToString(), new UTF8Encoding(true));
        return pdfFiles.ToArray();
    }
}

// ===================== 画像の上に重なった図形（取り消し線・枠・矢印・吹き出し等）の検出と合成 =====================
public class ExcelOverlayShape {
    public string Kind = "";
    public string Preset = "";
    public string Text = "";
    public string Strike = "";
    public string Fill = "";
    public string LineColor = "";
    public string Arrows = "";
    public string Flip = "";
    public double L;
    public double T;
    public double W;
    public double H;
    public double TipX = double.NaN;
    public double TipY = double.NaN;

    public bool IsLine {
        get {
            string p = Preset == null ? "" : Preset.ToLowerInvariant();
            if (Kind == "コネクタ") return true;
            if (p == "line" || p == "straightconnector1" || p.StartsWith("bentconnector", StringComparison.Ordinal) || p.StartsWith("curvedconnector", StringComparison.Ordinal)) return true;
            return false;
        }
    }

    public string SummaryText() {
        string t = Text == null ? "" : Text.Replace("\r", " ").Replace("\n", " ").Trim();
        if (t.Length > 30) t = t.Substring(0, 30) + "…";
        string p = Preset == null ? "" : Preset.ToLowerInvariant();
        if (IsLine) {
            string col = string.IsNullOrEmpty(LineColor) || LineColor == "なし" ? "" : LineColor;
            string s = "線" + (col.Length > 0 ? "(" + col + ")" : "");
            if (!string.IsNullOrEmpty(Arrows)) s += "[矢印]";
            return s;
        }
        string label;
        if (p.IndexOf("callout", StringComparison.Ordinal) >= 0) label = "吹き出し";
        else if (Kind == "テキストボックス") label = "テキストボックス";
        else if (p == "rect") label = "四角形";
        else if (p == "roundrect") label = "角丸四角形";
        else if (p == "ellipse") label = "楕円";
        else if (Kind == "グラフ等") label = "グラフ等";
        else label = string.IsNullOrEmpty(Kind) ? "図形" : Kind;
        string res = label;
        if (t.Length > 0) res += "「" + t + "」";
        if (!string.IsNullOrEmpty(LineColor) && LineColor != "なし" && t.Length == 0) res += "(" + LineColor + ")";
        if (Strike != null && Strike.Length > 0 && Strike != "なし") res += "[取り消し線]";
        return res;
    }
}

public static class ExcelOverlayRenderer {
    public static Color ParseColorLabel(string label, Color fallback) {
        if (string.IsNullOrEmpty(label)) return fallback;
        int h = label.IndexOf('#');
        if (h < 0 || h + 7 > label.Length) return fallback;
        try {
            int r = Convert.ToInt32(label.Substring(h + 1, 2), 16);
            int g = Convert.ToInt32(label.Substring(h + 3, 2), 16);
            int b = Convert.ToInt32(label.Substring(h + 5, 2), 16);
            return Color.FromArgb(r, g, b);
        } catch {
            return fallback;
        }
    }

    // 元画像の上に重なり図形を描き込む（Excel が無い環境向けの近似合成）
    public static Bitmap Render(Bitmap src, double imgL, double imgT, double imgW, double imgH, List<ExcelOverlayShape> shapes) {
        Bitmap bmp = new Bitmap(Math.Max(1, src.Width), Math.Max(1, src.Height), PixelFormat.Format24bppRgb);
        double sx = imgW > 0 ? bmp.Width / imgW : 1.0;
        double sy = imgH > 0 ? bmp.Height / imgH : 1.0;
        using (Graphics g = Graphics.FromImage(bmp)) {
            g.Clear(Color.White);
            g.DrawImage(src, new Rectangle(0, 0, bmp.Width, bmp.Height), 0, 0, src.Width, src.Height, GraphicsUnit.Pixel);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAlias;
            if (shapes == null) return bmp;
            foreach (ExcelOverlayShape s in shapes) {
                try {
                    DrawShape(g, s, imgL, imgT, sx, sy, bmp.Width);
                } catch {
                }
            }
        }
        return bmp;
    }

    private static void DrawShape(Graphics g, ExcelOverlayShape s, double imgL, double imgT, double sx, double sy, int bmpW) {
        float x = (float)((s.L - imgL) * sx);
        float y = (float)((s.T - imgT) * sy);
        float w = (float)(Math.Max(0, s.W) * sx);
        float h = (float)(Math.Max(0, s.H) * sy);
        float stroke = (float)Math.Max(2.0, 1.5 * (sx + sy) / 2.0);
        Color lineCol = ParseColorLabel(s.LineColor, Color.FromArgb(64, 64, 64));
        bool noLine = s.LineColor == "なし";
        if (s.IsLine) {
            bool fh = s.Flip != null && s.Flip.IndexOf("水平", StringComparison.Ordinal) >= 0;
            bool fv = s.Flip != null && s.Flip.IndexOf("垂直", StringComparison.Ordinal) >= 0;
            float x1 = fh ? x + w : x;
            float y1 = fv ? y + h : y;
            float x2 = fh ? x : x + w;
            float y2 = fv ? y : y + h;
            if (s.LineColor == null || s.LineColor.Length == 0) lineCol = Color.Black;
            using (Pen pen = new Pen(lineCol, stroke)) {
                pen.StartCap = LineCap.Flat;
                pen.EndCap = LineCap.Flat;
                string ar = s.Arrows == null ? "" : s.Arrows;
                if (ar.IndexOf("始点", StringComparison.Ordinal) >= 0) pen.StartCap = LineCap.ArrowAnchor;
                if (ar.IndexOf("終点", StringComparison.Ordinal) >= 0 || (ar.Length == 0 && (s.Preset ?? "").ToLowerInvariant().IndexOf("arrow", StringComparison.Ordinal) >= 0)) pen.EndCap = LineCap.ArrowAnchor;
                g.DrawLine(pen, x1, y1, x2, y2);
            }
            return;
        }
        RectangleF rect = new RectangleF(x, y, Math.Max(1f, w), Math.Max(1f, h));
        string p = (s.Preset ?? "").ToLowerInvariant();
        bool ellipse = p == "ellipse" || p == "wedgeellipsecallout";
        bool hasFill = !string.IsNullOrEmpty(s.Fill) && s.Fill != "なし";
        if (hasFill) {
            Color fc = ParseColorLabel(s.Fill, Color.White);
            using (Brush br = new SolidBrush(Color.FromArgb(170, fc.R, fc.G, fc.B))) {
                if (ellipse) g.FillEllipse(br, rect); else g.FillRectangle(br, rect);
            }
        }
        bool isTextBox = s.Kind == "テキストボックス";
        if (!noLine && (!isTextBox || !string.IsNullOrEmpty(s.LineColor))) {
            using (Pen pen = new Pen(lineCol, Math.Max(1.5f, stroke * 0.75f))) {
                if (ellipse) g.DrawEllipse(pen, rect); else g.DrawRectangle(pen, rect.X, rect.Y, rect.Width, rect.Height);
            }
        }
        if (p.IndexOf("callout", StringComparison.Ordinal) >= 0 && !double.IsNaN(s.TipX) && !double.IsNaN(s.TipY)) {
            float tx = (float)((s.TipX - imgL) * sx);
            float ty = (float)((s.TipY - imgT) * sy);
            float cx = rect.X + rect.Width / 2f;
            float cy = rect.Y + rect.Height / 2f;
            float ex = Math.Max(rect.Left, Math.Min(rect.Right, tx));
            float ey = Math.Max(rect.Top, Math.Min(rect.Bottom, ty));
            if (Math.Abs(tx - cx) > rect.Width / 2f || Math.Abs(ty - cy) > rect.Height / 2f) {
                using (Pen pen = new Pen(noLine ? lineCol : lineCol, Math.Max(1.5f, stroke * 0.75f))) {
                    g.DrawLine(pen, ex, ey, tx, ty);
                }
            }
        }
        string text = s.Text == null ? "" : s.Text.Replace("\r", "").Trim();
        if (text.Length > 0) {
            float size = Math.Max(7f, Math.Min(rect.Height * 0.45f, bmpW / 40f));
            FontStyle fs = FontStyle.Regular;
            if (s.Strike != null && s.Strike.Length > 0 && s.Strike != "なし") fs |= FontStyle.Strikeout;
            Font font = null;
            try { font = new Font("Meiryo", size, fs, GraphicsUnit.Pixel); } catch { font = new Font(FontFamily.GenericSansSerif, size, fs, GraphicsUnit.Pixel); }
            using (font)
            using (Brush tb = new SolidBrush(Color.Black))
            using (StringFormat sf = new StringFormat()) {
                sf.Alignment = isTextBox ? StringAlignment.Near : StringAlignment.Center;
                sf.LineAlignment = isTextBox ? StringAlignment.Near : StringAlignment.Center;
                g.DrawString(text, font, tb, rect, sf);
            }
        }
    }
}
"@

Add-Type -TypeDefinition $excelImgPdfCs -Language CSharp -ReferencedAssemblies @("System.Drawing", "System.IO.Compression", "System.IO.Compression.FileSystem")

# ===== 有効シート全体 PDF 出力（軽量化＋階層しおり＋自動分割） =====
$excelSheetPdfCs = @"
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;

public class ExcelSheetPdfOptions
{
    public int MaxPages = 100;
    public double MaxSizeMB = 50.0;
    public int JpegQuality = 80;
    public int MaxImageWidthPx = 1600;
    public bool OptimizeImages = true;
    public bool FitToOnePageWide = true;
    public bool IncludeHiddenSheets = false;
    public bool OnlyVisualSheets = true;
    public bool DropBlankPages = true;

    public ExcelSheetPdfOptions() { }
}

public class ExcelSheetPdfInput
{
    public string WorkbookName = "";
    public string SheetName = "";
    public string TempPdfPath = "";
    public long RawBytes = 0;
    public string Status = "OK";
    public string Note = "";
}

public class ExcelSheetPdfIndexRow
{
    public string PdfFileName = "";
    public string WorkbookName = "";
    public string SheetName = "";
    public int StartPage = 0;
    public int PageCount = 0;
    public double RawSizeKB = 0;
    public string Status = "";
}

public class ExcelSheetPdfResult
{
    public List<string> WrittenPdfPaths = new List<string>();
    public List<ExcelSheetPdfIndexRow> IndexRows = new List<ExcelSheetPdfIndexRow>();
    public string IndexCsvPath = "";
    public int TotalPages = 0;
    public long TotalRawBytes = 0;
    public long TotalOutputBytes = 0;
    public int ExportedSheetCount = 0;
    public int SkippedSheetCount = 0;
    public int DroppedBlankPageCount = 0;
    public int OptimizedImageCount = 0;
    public int DedupedStreamCount = 0;
}

internal abstract class SPdfObj
{
    public abstract void WriteTo(Stream s);
}

internal sealed class SPdfNull : SPdfObj
{
    public static readonly SPdfNull Instance = new SPdfNull();
    public override void WriteTo(Stream s)
    {
        byte[] b = Encoding.ASCII.GetBytes("null");
        s.Write(b, 0, b.Length);
    }
}

internal sealed class SPdfBool : SPdfObj
{
    public bool Value;
    public SPdfBool(bool v) { Value = v; }
    public override void WriteTo(Stream s)
    {
        byte[] b = Encoding.ASCII.GetBytes(Value ? "true" : "false");
        s.Write(b, 0, b.Length);
    }
}

internal sealed class SPdfInt : SPdfObj
{
    public long Value;
    public SPdfInt(long v) { Value = v; }
    public override void WriteTo(Stream s)
    {
        byte[] b = Encoding.ASCII.GetBytes(Value.ToString(CultureInfo.InvariantCulture));
        s.Write(b, 0, b.Length);
    }
}

internal sealed class SPdfReal : SPdfObj
{
    public double Value;
    public SPdfReal(double v) { Value = v; }
    public override void WriteTo(Stream s)
    {
        byte[] b = Encoding.ASCII.GetBytes(Value.ToString("0.####", CultureInfo.InvariantCulture));
        s.Write(b, 0, b.Length);
    }
}

internal sealed class SPdfName : SPdfObj
{
    public string Name;
    public SPdfName(string n) { Name = n; }
    public override void WriteTo(Stream s)
    {
        s.WriteByte((byte)'/');
        byte[] utf8 = Encoding.UTF8.GetBytes(Name ?? "");
        for (int i = 0; i < utf8.Length; i++)
        {
            byte c = utf8[i];
            if (c < 0x21 || c > 0x7E || c == '#' || c == '/' || c == '(' || c == ')' ||
                c == '<' || c == '>' || c == '[' || c == ']' || c == '{' || c == '}' || c == '%')
            {
                byte[] hex = Encoding.ASCII.GetBytes("#" + c.ToString("X2", CultureInfo.InvariantCulture));
                s.Write(hex, 0, hex.Length);
            }
            else
            {
                s.WriteByte(c);
            }
        }
    }
}

internal sealed class SPdfString : SPdfObj
{
    public byte[] Bytes;
    public bool IsHex;
    public SPdfString(byte[] bytes, bool isHex) { Bytes = bytes ?? new byte[0]; IsHex = isHex; }
    public static SPdfString FromUtf16Be(string text)
    {
        byte[] body = Encoding.BigEndianUnicode.GetBytes(text ?? "");
        byte[] buf = new byte[body.Length + 2];
        buf[0] = 0xFE;
        buf[1] = 0xFF;
        Buffer.BlockCopy(body, 0, buf, 2, body.Length);
        return new SPdfString(buf, true);
    }
    public override void WriteTo(Stream s)
    {
        if (IsHex)
        {
            s.WriteByte((byte)'<');
            char[] hexChars = "0123456789ABCDEF".ToCharArray();
            byte[] outBuf = new byte[Bytes.Length * 2];
            for (int i = 0; i < Bytes.Length; i++)
            {
                outBuf[i * 2] = (byte)hexChars[(Bytes[i] >> 4) & 0xF];
                outBuf[i * 2 + 1] = (byte)hexChars[Bytes[i] & 0xF];
            }
            s.Write(outBuf, 0, outBuf.Length);
            s.WriteByte((byte)'>');
        }
        else
        {
            s.WriteByte((byte)'(');
            for (int i = 0; i < Bytes.Length; i++)
            {
                byte b = Bytes[i];
                if (b == '(' || b == ')' || b == '\\')
                {
                    s.WriteByte((byte)'\\');
                    s.WriteByte(b);
                }
                else if (b == '\r') { s.WriteByte((byte)'\\'); s.WriteByte((byte)'r'); }
                else if (b == '\n') { s.WriteByte((byte)'\\'); s.WriteByte((byte)'n'); }
                else { s.WriteByte(b); }
            }
            s.WriteByte((byte)')');
        }
    }
}

internal sealed class SPdfRef : SPdfObj
{
    public int ObjNum;
    public int Gen;
    public SPdfRef(int objNum, int gen) { ObjNum = objNum; Gen = gen; }
    public override void WriteTo(Stream s)
    {
        byte[] b = Encoding.ASCII.GetBytes(ObjNum.ToString(CultureInfo.InvariantCulture) + " " + Gen.ToString(CultureInfo.InvariantCulture) + " R");
        s.Write(b, 0, b.Length);
    }
}

internal sealed class SPdfArray : SPdfObj
{
    public List<SPdfObj> Items = new List<SPdfObj>();
    public override void WriteTo(Stream s)
    {
        s.WriteByte((byte)'[');
        for (int i = 0; i < Items.Count; i++)
        {
            if (i > 0) s.WriteByte((byte)' ');
            Items[i].WriteTo(s);
        }
        s.WriteByte((byte)']');
    }
}

internal sealed class SPdfDict : SPdfObj
{
    public Dictionary<string, SPdfObj> Map = new Dictionary<string, SPdfObj>(StringComparer.Ordinal);
    public List<string> Keys = new List<string>();
    public SPdfObj Get(string key)
    {
        SPdfObj v;
        return Map.TryGetValue(key, out v) ? v : null;
    }
    public void Set(string key, SPdfObj val)
    {
        if (!Map.ContainsKey(key)) Keys.Add(key);
        Map[key] = val;
    }
    public void Remove(string key)
    {
        if (Map.Remove(key)) Keys.Remove(key);
    }
    public override void WriteTo(Stream s)
    {
        byte[] open = Encoding.ASCII.GetBytes("<<");
        s.Write(open, 0, open.Length);
        for (int i = 0; i < Keys.Count; i++)
        {
            string k = Keys[i];
            SPdfObj v;
            if (!Map.TryGetValue(k, out v) || v == null) continue;
            s.WriteByte((byte)' ');
            new SPdfName(k).WriteTo(s);
            s.WriteByte((byte)' ');
            v.WriteTo(s);
        }
        byte[] close = Encoding.ASCII.GetBytes(" >>");
        s.Write(close, 0, close.Length);
    }
}

internal sealed class SPdfStream : SPdfObj
{
    public SPdfDict Dict = new SPdfDict();
    public byte[] Data = new byte[0];
    public override void WriteTo(Stream s)
    {
        Dict.Set("Length", new SPdfInt(Data.Length));
        Dict.WriteTo(s);
        byte[] st = Encoding.ASCII.GetBytes("\nstream\n");
        s.Write(st, 0, st.Length);
        if (Data.Length > 0) s.Write(Data, 0, Data.Length);
        byte[] en = Encoding.ASCII.GetBytes("\nendstream");
        s.Write(en, 0, en.Length);
    }
}

internal sealed class SPdfDoc
{
    private byte[] _raw;
    public Dictionary<int, SPdfObj> Objects = new Dictionary<int, SPdfObj>();
    public SPdfDict Trailer = new SPdfDict();
    private Dictionary<int, long> _xrefOffsets = new Dictionary<int, long>();
    private Dictionary<int, int[]> _xrefCompressed = new Dictionary<int, int[]>();
    private int _nextObjNum = 1;

    public static SPdfDoc Load(byte[] bytes)
    {
        SPdfDoc doc = new SPdfDoc();
        doc._raw = bytes;
        doc.ParseXRefAndObjects();
        return doc;
    }

    public int AllocateObjNum()
    {
        while (Objects.ContainsKey(_nextObjNum)) _nextObjNum++;
        int id = _nextObjNum;
        _nextObjNum++;
        return id;
    }

    public int AddObject(SPdfObj obj)
    {
        int id = AllocateObjNum();
        Objects[id] = obj;
        return id;
    }

    public SPdfObj Resolve(SPdfObj obj)
    {
        int guard = 0;
        while (obj is SPdfRef && guard < 16)
        {
            SPdfRef r = (SPdfRef)obj;
            SPdfObj target = GetObject(r.ObjNum);
            if (target == null) return null;
            obj = target;
            guard++;
        }
        return obj;
    }

    public SPdfObj GetObject(int objNum)
    {
        SPdfObj existing;
        if (Objects.TryGetValue(objNum, out existing)) return existing;

        long offset;
        if (_xrefOffsets.TryGetValue(objNum, out offset))
        {
            SPdfObj parsed = ParseIndirectObjectAt((int)offset, objNum);
            if (parsed != null)
            {
                Objects[objNum] = parsed;
                return parsed;
            }
        }

        int[] comp;
        if (_xrefCompressed.TryGetValue(objNum, out comp))
        {
            LoadObjectStream(comp[0]);
            if (Objects.TryGetValue(objNum, out existing)) return existing;
        }
        return null;
    }

    public void LoadAllObjects()
    {
        List<int> allNums = new List<int>(_xrefOffsets.Keys);
        for (int i = 0; i < allNums.Count; i++) GetObject(allNums[i]);
        List<int> compNums = new List<int>(_xrefCompressed.Keys);
        for (int i = 0; i < compNums.Count; i++) GetObject(compNums[i]);
        foreach (int k in Objects.Keys)
        {
            if (k >= _nextObjNum) _nextObjNum = k + 1;
        }
    }

    private void ParseXRefAndObjects()
    {
        int startXrefPos = FindLastAscii(_raw, "startxref");
        if (startXrefPos < 0) throw new InvalidDataException("PDF startxref not found.");
        int pos = startXrefPos + 9;
        SkipWs(_raw, ref pos);
        long xrefOffset = ReadIntAt(_raw, ref pos);
        HashSet<long> visited = new HashSet<long>();
        ParseXRefAt(xrefOffset, visited, true);
        LoadAllObjects();
    }

    private void ParseXRefAt(long offset, HashSet<long> visited, bool isPrimary)
    {
        if (offset < 0 || offset >= _raw.Length || visited.Contains(offset)) return;
        visited.Add(offset);
        int pos = (int)offset;
        SkipWs(_raw, ref pos);

        if (MatchAscii(_raw, pos, "xref"))
        {
            pos += 4;
            SkipWs(_raw, ref pos);
            while (pos < _raw.Length && !MatchAscii(_raw, pos, "trailer"))
            {
                int startObj = (int)ReadIntAt(_raw, ref pos);
                SkipWs(_raw, ref pos);
                int count = (int)ReadIntAt(_raw, ref pos);
                SkipWs(_raw, ref pos);
                for (int i = 0; i < count; i++)
                {
                    long objOff = ReadIntAt(_raw, ref pos);
                    SkipWs(_raw, ref pos);
                    ReadIntAt(_raw, ref pos); // gen
                    SkipWs(_raw, ref pos);
                    char flag = pos < _raw.Length ? (char)_raw[pos++] : 'f';
                    SkipWs(_raw, ref pos);
                    int objNum = startObj + i;
                    if (flag == 'n' && !_xrefOffsets.ContainsKey(objNum) && !_xrefCompressed.ContainsKey(objNum))
                    {
                        _xrefOffsets[objNum] = objOff;
                        if (objNum >= _nextObjNum) _nextObjNum = objNum + 1;
                    }
                }
            }
            if (MatchAscii(_raw, pos, "trailer"))
            {
                pos += 7;
                SkipWs(_raw, ref pos);
                SPdfDict tr = ParseObject(_raw, ref pos) as SPdfDict;
                if (tr != null)
                {
                    if (isPrimary) Trailer = tr;
                    SPdfInt xrefStm = tr.Get("XRefStm") as SPdfInt;
                    if (xrefStm != null) ParseXRefAt(xrefStm.Value, visited, false);
                    SPdfInt prev = tr.Get("Prev") as SPdfInt;
                    if (prev != null) ParseXRefAt(prev.Value, visited, false);
                }
            }
        }
        else
        {
            SPdfStream xstm = ParseIndirectObjectAt(pos, -1) as SPdfStream;
            if (xstm == null) throw new InvalidDataException("PDF XRef stream parse failed.");
            if (isPrimary) Trailer = xstm.Dict;

            byte[] decoded = DecodeStream(xstm);
            SPdfArray wArr = xstm.Dict.Get("W") as SPdfArray;
            if (wArr == null || wArr.Items.Count < 3) throw new InvalidDataException("Invalid PDF XRef /W.");
            int w0 = (int)((SPdfInt)wArr.Items[0]).Value;
            int w1 = (int)((SPdfInt)wArr.Items[1]).Value;
            int w2 = (int)((SPdfInt)wArr.Items[2]).Value;
            int rowSize = w0 + w1 + w2;

            List<int> ranges = new List<int>();
            SPdfArray idxArr = xstm.Dict.Get("Index") as SPdfArray;
            if (idxArr != null && idxArr.Items.Count >= 2)
            {
                for (int i = 0; i < idxArr.Items.Count; i++)
                    ranges.Add((int)((SPdfInt)idxArr.Items[i]).Value);
            }
            else
            {
                SPdfInt sizeObj = xstm.Dict.Get("Size") as SPdfInt;
                ranges.Add(0);
                ranges.Add(sizeObj != null ? (int)sizeObj.Value : 0);
            }

            int off = 0;
            for (int r = 0; r + 1 < ranges.Count; r += 2)
            {
                int startNum = ranges[r];
                int count = ranges[r + 1];
                for (int i = 0; i < count; i++)
                {
                    if (off + rowSize > decoded.Length) break;
                    long f0 = w0 == 0 ? 1 : ReadBigEndian(decoded, off, w0);
                    long f1 = ReadBigEndian(decoded, off + w0, w1);
                    long f2 = ReadBigEndian(decoded, off + w0 + w1, w2);
                    off += rowSize;

                    int objNum = startNum + i;
                    if (!_xrefOffsets.ContainsKey(objNum) && !_xrefCompressed.ContainsKey(objNum))
                    {
                        if (f0 == 1)
                        {
                            _xrefOffsets[objNum] = f1;
                            if (objNum >= _nextObjNum) _nextObjNum = objNum + 1;
                        }
                        else if (f0 == 2)
                        {
                            _xrefCompressed[objNum] = new int[] { (int)f1, (int)f2 };
                            if (objNum >= _nextObjNum) _nextObjNum = objNum + 1;
                        }
                    }
                }
            }
            SPdfInt prev = xstm.Dict.Get("Prev") as SPdfInt;
            if (prev != null) ParseXRefAt(prev.Value, visited, false);
        }
    }

    private void LoadObjectStream(int stmObjNum)
    {
        SPdfStream stm = GetObject(stmObjNum) as SPdfStream;
        if (stm == null) return;
        SPdfInt nObj = stm.Dict.Get("N") as SPdfInt;
        SPdfInt firstObj = stm.Dict.Get("First") as SPdfInt;
        if (nObj == null || firstObj == null) return;

        byte[] data = DecodeStream(stm);
        int n = (int)nObj.Value;
        int first = (int)firstObj.Value;
        int pos = 0;
        int[] nums = new int[n];
        int[] offs = new int[n];
        for (int i = 0; i < n; i++)
        {
            SkipWs(data, ref pos);
            nums[i] = (int)ReadIntAt(data, ref pos);
            SkipWs(data, ref pos);
            offs[i] = (int)ReadIntAt(data, ref pos);
        }
        for (int i = 0; i < n; i++)
        {
            if (Objects.ContainsKey(nums[i])) continue;
            int p = first + offs[i];
            if (p < 0 || p >= data.Length) continue;
            SkipWs(data, ref p);
            SPdfObj obj = ParseObject(data, ref p);
            if (obj != null) Objects[nums[i]] = obj;
        }
    }

    private SPdfObj ParseIndirectObjectAt(int pos, int expectedObjNum)
    {
        if (pos < 0 || pos >= _raw.Length) return null;
        SkipWs(_raw, ref pos);
        int objNum = (int)ReadIntAt(_raw, ref pos);
        if (expectedObjNum >= 0 && objNum != expectedObjNum) { /* tolerate */ }
        SkipWs(_raw, ref pos);
        ReadIntAt(_raw, ref pos); // gen
        SkipWs(_raw, ref pos);
        if (!MatchAscii(_raw, pos, "obj")) return null;
        pos += 3;
        SkipWs(_raw, ref pos);
        SPdfObj val = ParseObject(_raw, ref pos);
        SkipWs(_raw, ref pos);

        SPdfDict dict = val as SPdfDict;
        if (dict != null && MatchAscii(_raw, pos, "stream"))
        {
            pos += 6;
            if (pos < _raw.Length && _raw[pos] == '\r') pos++;
            if (pos < _raw.Length && _raw[pos] == '\n') pos++;

            int len = -1;
            SPdfObj lenObj = dict.Get("Length");
            if (lenObj is SPdfInt) len = (int)((SPdfInt)lenObj).Value;
            else if (lenObj is SPdfRef)
            {
                SPdfInt resolved = Resolve(lenObj) as SPdfInt;
                if (resolved != null) len = (int)resolved.Value;
            }

            if (len < 0 || pos + len > _raw.Length)
            {
                int endStm = FindAsciiFrom(_raw, pos, "endstream");
                if (endStm < 0) len = Math.Max(0, _raw.Length - pos);
                else
                {
                    len = endStm - pos;
                    while (len > 0 && (_raw[pos + len - 1] == '\n' || _raw[pos + len - 1] == '\r')) len--;
                }
            }
            byte[] data = new byte[Math.Max(0, len)];
            if (len > 0) Buffer.BlockCopy(_raw, pos, data, 0, len);
            SPdfStream stm = new SPdfStream();
            stm.Dict = dict;
            stm.Data = data;
            return stm;
        }
        return val;
    }

    public static byte[] DecodeStream(SPdfStream stm)
    {
        SPdfObj filterObj = stm.Dict.Get("Filter");
        string filterName = null;
        if (filterObj is SPdfName) filterName = ((SPdfName)filterObj).Name;
        else if (filterObj is SPdfArray)
        {
            SPdfArray arr = (SPdfArray)filterObj;
            if (arr.Items.Count == 1 && arr.Items[0] is SPdfName)
                filterName = ((SPdfName)arr.Items[0]).Name;
        }
        if (string.IsNullOrEmpty(filterName)) return stm.Data;
        if (filterName != "FlateDecode") return stm.Data;

        byte[] raw = FlateDecompress(stm.Data);

        SPdfDict dp = stm.Dict.Get("DecodeParms") as SPdfDict;
        if (dp == null)
        {
            SPdfArray dpa = stm.Dict.Get("DecodeParms") as SPdfArray;
            if (dpa != null && dpa.Items.Count > 0) dp = dpa.Items[0] as SPdfDict;
        }
        if (dp != null)
        {
            SPdfInt predObj = dp.Get("Predictor") as SPdfInt;
            int predictor = predObj != null ? (int)predObj.Value : 1;
            if (predictor >= 10)
            {
                SPdfInt colsObj = dp.Get("Columns") as SPdfInt;
                SPdfInt colorsObj = dp.Get("Colors") as SPdfInt;
                SPdfInt bpcObj = dp.Get("BitsPerComponent") as SPdfInt;
                int cols = colsObj != null ? (int)colsObj.Value : 1;
                int colors = colorsObj != null ? (int)colorsObj.Value : 1;
                int bpc = bpcObj != null ? (int)bpcObj.Value : 8;
                int bpp = Math.Max(1, (colors * bpc + 7) / 8);
                int rowBytes = (cols * colors * bpc + 7) / 8;
                int stride = rowBytes + 1;
                int rows = raw.Length / stride;
                byte[] outBuf = new byte[rows * rowBytes];
                byte[] prevRow = new byte[rowBytes];
                for (int r = 0; r < rows; r++)
                {
                    int srcOff = r * stride;
                    int dstOff = r * rowBytes;
                    byte pType = raw[srcOff];
                    for (int c = 0; c < rowBytes; c++)
                    {
                        byte x = raw[srcOff + 1 + c];
                        byte a = c >= bpp ? outBuf[dstOff + c - bpp] : (byte)0;
                        byte b = prevRow[c];
                        byte cp = c >= bpp ? prevRow[c - bpp] : (byte)0;
                        byte v = x;
                        if (pType == 1) v = (byte)((x + a) & 0xFF);
                        else if (pType == 2) v = (byte)((x + b) & 0xFF);
                        else if (pType == 3) v = (byte)((x + ((a + b) >> 1)) & 0xFF);
                        else if (pType == 4)
                        {
                            int p = a + b - cp;
                            int pa = Math.Abs(p - a);
                            int pb = Math.Abs(p - b);
                            int pc = Math.Abs(p - cp);
                            byte pr = (pa <= pb && pa <= pc) ? a : (pb <= pc ? b : cp);
                            v = (byte)((x + pr) & 0xFF);
                        }
                        outBuf[dstOff + c] = v;
                    }
                    Buffer.BlockCopy(outBuf, dstOff, prevRow, 0, rowBytes);
                }
                return outBuf;
            }
        }
        return raw;
    }

    public static byte[] FlateDecompress(byte[] data)
    {
        if (data == null || data.Length == 0) return new byte[0];
        int offset = 0;
        if (data.Length >= 2 && (data[0] & 0x0F) == 8) offset = 2;
        try
        {
            using (MemoryStream src = new MemoryStream(data, offset, data.Length - offset))
            using (DeflateStream ds = new DeflateStream(src, CompressionMode.Decompress))
            using (MemoryStream dst = new MemoryStream())
            {
                ds.CopyTo(dst);
                return dst.ToArray();
            }
        }
        catch
        {
            if (offset != 0)
            {
                using (MemoryStream src = new MemoryStream(data, 0, data.Length))
                using (DeflateStream ds = new DeflateStream(src, CompressionMode.Decompress))
                using (MemoryStream dst = new MemoryStream())
                {
                    ds.CopyTo(dst);
                    return dst.ToArray();
                }
            }
            throw;
        }
    }

    public static byte[] FlateCompress(byte[] data)
    {
        using (MemoryStream ms = new MemoryStream())
        {
            ms.WriteByte(0x78);
            ms.WriteByte(0x9C);
            using (DeflateStream ds = new DeflateStream(ms, CompressionMode.Compress, true))
            {
                if (data.Length > 0) ds.Write(data, 0, data.Length);
            }
            uint s1 = 1;
            uint s2 = 0;
            for (int i = 0; i < data.Length; i++)
            {
                s1 = (s1 + data[i]) % 65521;
                s2 = (s2 + s1) % 65521;
            }
            uint adler = (s2 << 16) | s1;
            ms.WriteByte((byte)((adler >> 24) & 0xFF));
            ms.WriteByte((byte)((adler >> 16) & 0xFF));
            ms.WriteByte((byte)((adler >> 8) & 0xFF));
            ms.WriteByte((byte)(adler & 0xFF));
            return ms.ToArray();
        }
    }

    public byte[] SaveBytes()
    {
        using (MemoryStream ms = new MemoryStream())
        {
            byte[] header = new byte[] {
                (byte)'%', (byte)'P', (byte)'D', (byte)'F', (byte)'-', (byte)'1', (byte)'.', (byte)'5', (byte)'\n',
                (byte)'%', 0xE2, 0xE3, 0xCF, 0xD3, (byte)'\n'
            };
            ms.Write(header, 0, header.Length);

            int maxId = 0;
            foreach (int k in Objects.Keys) if (k > maxId) maxId = k;
            long[] offsets = new long[maxId + 1];

            for (int id = 1; id <= maxId; id++)
            {
                SPdfObj obj;
                if (!Objects.TryGetValue(id, out obj) || obj == null) continue;
                offsets[id] = ms.Position;
                byte[] open = Encoding.ASCII.GetBytes(id.ToString(CultureInfo.InvariantCulture) + " 0 obj\n");
                ms.Write(open, 0, open.Length);
                obj.WriteTo(ms);
                byte[] close = Encoding.ASCII.GetBytes("\nendobj\n");
                ms.Write(close, 0, close.Length);
            }

            long xrefPos = ms.Position;
            StringBuilder xref = new StringBuilder();
            xref.Append("xref\n0 ");
            xref.Append((maxId + 1).ToString(CultureInfo.InvariantCulture));
            xref.Append("\n0000000000 65535 f \n");
            for (int id = 1; id <= maxId; id++)
            {
                if (offsets[id] > 0)
                    xref.Append(offsets[id].ToString("D10", CultureInfo.InvariantCulture) + " 00000 n \n");
                else
                    xref.Append("0000000000 65535 f \n");
            }
            byte[] xb = Encoding.ASCII.GetBytes(xref.ToString());
            ms.Write(xb, 0, xb.Length);

            Trailer.Set("Size", new SPdfInt(maxId + 1));
            Trailer.Remove("Prev");
            Trailer.Remove("XRefStm");
            Trailer.Remove("W");
            Trailer.Remove("Index");
            Trailer.Remove("Filter");
            Trailer.Remove("DecodeParms");
            Trailer.Remove("Length");
            Trailer.Remove("Type");

            byte[] trOpen = Encoding.ASCII.GetBytes("trailer\n");
            ms.Write(trOpen, 0, trOpen.Length);
            Trailer.WriteTo(ms);
            byte[] trEnd = Encoding.ASCII.GetBytes("\nstartxref\n" + xrefPos.ToString(CultureInfo.InvariantCulture) + "\n%%EOF\n");
            ms.Write(trEnd, 0, trEnd.Length);
            return ms.ToArray();
        }
    }

    private static SPdfObj ParseObject(byte[] data, ref int pos)
    {
        SkipWs(data, ref pos);
        if (pos >= data.Length) return null;
        byte b = data[pos];

        if (b == '/') return ParseName(data, ref pos);
        if (b == '(') return ParseLiteralString(data, ref pos);
        if (b == '<')
        {
            if (pos + 1 < data.Length && data[pos + 1] == '<')
            {
                pos += 2;
                SPdfDict dict = new SPdfDict();
                while (true)
                {
                    SkipWs(data, ref pos);
                    if (pos >= data.Length) break;
                    if (data[pos] == '>' && pos + 1 < data.Length && data[pos + 1] == '>') { pos += 2; break; }
                    SPdfName key = ParseName(data, ref pos);
                    if (key == null) break;
                    SPdfObj val = ParseObject(data, ref pos);
                    if (val != null) dict.Set(key.Name, val);
                }
                return dict;
            }
            return ParseHexString(data, ref pos);
        }
        if (b == '[')
        {
            pos++;
            SPdfArray arr = new SPdfArray();
            while (true)
            {
                SkipWs(data, ref pos);
                if (pos >= data.Length) break;
                if (data[pos] == ']') { pos++; break; }
                SPdfObj item = ParseObject(data, ref pos);
                if (item == null) break;
                arr.Items.Add(item);
            }
            return arr;
        }

        string tok = ReadToken(data, ref pos);
        if (tok == "null") return SPdfNull.Instance;
        if (tok == "true") return new SPdfBool(true);
        if (tok == "false") return new SPdfBool(false);

        long iv;
        if (long.TryParse(tok, NumberStyles.Integer, CultureInfo.InvariantCulture, out iv))
        {
            int save = pos;
            SkipWs(data, ref pos);
            string tok2 = ReadToken(data, ref pos);
            long gen;
            if (long.TryParse(tok2, NumberStyles.Integer, CultureInfo.InvariantCulture, out gen))
            {
                SkipWs(data, ref pos);
                string tok3 = ReadToken(data, ref pos);
                if (tok3 == "R") return new SPdfRef((int)iv, (int)gen);
            }
            pos = save;
            return new SPdfInt(iv);
        }
        double dv;
        if (double.TryParse(tok, NumberStyles.Float, CultureInfo.InvariantCulture, out dv))
            return new SPdfReal(dv);
        return SPdfNull.Instance;
    }

    private static SPdfName ParseName(byte[] data, ref int pos)
    {
        if (pos >= data.Length || data[pos] != '/') return null;
        pos++;
        using (MemoryStream ms = new MemoryStream())
        {
            while (pos < data.Length && !IsDelimiterOrWs(data[pos]))
            {
                if (data[pos] == '#' && pos + 2 < data.Length)
                {
                    int h1 = HexVal(data[pos + 1]);
                    int h2 = HexVal(data[pos + 2]);
                    if (h1 >= 0 && h2 >= 0) { ms.WriteByte((byte)((h1 << 4) | h2)); pos += 3; continue; }
                }
                ms.WriteByte(data[pos++]);
            }
            return new SPdfName(Encoding.UTF8.GetString(ms.ToArray()));
        }
    }

    private static SPdfString ParseLiteralString(byte[] data, ref int pos)
    {
        pos++;
        using (MemoryStream ms = new MemoryStream())
        {
            int depth = 1;
            while (pos < data.Length && depth > 0)
            {
                byte b = data[pos++];
                if (b == '\\')
                {
                    if (pos >= data.Length) break;
                    byte nb = data[pos++];
                    if (nb == 'n') ms.WriteByte((byte)'\n');
                    else if (nb == 'r') ms.WriteByte((byte)'\r');
                    else if (nb == 't') ms.WriteByte((byte)'\t');
                    else if (nb == 'b') ms.WriteByte((byte)'\b');
                    else if (nb == 'f') ms.WriteByte((byte)'\f');
                    else if (nb == '\r') { if (pos < data.Length && data[pos] == '\n') pos++; }
                    else if (nb == '\n') { }
                    else if (nb >= '0' && nb <= '7')
                    {
                        int oct = nb - '0';
                        for (int k = 0; k < 2 && pos < data.Length && data[pos] >= '0' && data[pos] <= '7'; k++)
                            oct = (oct << 3) | (data[pos++] - '0');
                        ms.WriteByte((byte)(oct & 0xFF));
                    }
                    else ms.WriteByte(nb);
                }
                else if (b == '(') { depth++; ms.WriteByte(b); }
                else if (b == ')') { depth--; if (depth > 0) ms.WriteByte(b); }
                else ms.WriteByte(b);
            }
            return new SPdfString(ms.ToArray(), false);
        }
    }

    private static SPdfString ParseHexString(byte[] data, ref int pos)
    {
        pos++;
        using (MemoryStream ms = new MemoryStream())
        {
            int hi = -1;
            while (pos < data.Length)
            {
                byte b = data[pos++];
                if (b == '>') break;
                int v = HexVal(b);
                if (v < 0) continue;
                if (hi < 0) hi = v;
                else { ms.WriteByte((byte)((hi << 4) | v)); hi = -1; }
            }
            if (hi >= 0) ms.WriteByte((byte)(hi << 4));
            return new SPdfString(ms.ToArray(), true);
        }
    }

    private static int HexVal(byte b)
    {
        if (b >= '0' && b <= '9') return b - '0';
        if (b >= 'a' && b <= 'f') return b - 'a' + 10;
        if (b >= 'A' && b <= 'F') return b - 'A' + 10;
        return -1;
    }

    private static void SkipWs(byte[] data, ref int pos)
    {
        while (pos < data.Length)
        {
            byte b = data[pos];
            if (b == ' ' || b == '\t' || b == '\r' || b == '\n' || b == 0 || b == 12) pos++;
            else if (b == '%') { while (pos < data.Length && data[pos] != '\n' && data[pos] != '\r') pos++; }
            else break;
        }
    }

    private static bool IsDelimiterOrWs(byte b)
    {
        return b == ' ' || b == '\t' || b == '\r' || b == '\n' || b == 0 || b == 12 ||
               b == '(' || b == ')' || b == '<' || b == '>' || b == '[' || b == ']' ||
               b == '{' || b == '}' || b == '/' || b == '%';
    }

    private static string ReadToken(byte[] data, ref int pos)
    {
        int start = pos;
        while (pos < data.Length && !IsDelimiterOrWs(data[pos])) pos++;
        return Encoding.ASCII.GetString(data, start, pos - start);
    }

    private static long ReadIntAt(byte[] data, ref int pos)
    {
        string tok = ReadToken(data, ref pos);
        long v;
        return long.TryParse(tok, NumberStyles.Integer, CultureInfo.InvariantCulture, out v) ? v : 0;
    }

    private static long ReadBigEndian(byte[] data, int off, int len)
    {
        long v = 0;
        for (int i = 0; i < len; i++) v = (v << 8) | data[off + i];
        return v;
    }

    private static bool MatchAscii(byte[] data, int pos, string s)
    {
        if (pos < 0 || pos + s.Length > data.Length) return false;
        for (int i = 0; i < s.Length; i++) if (data[pos + i] != (byte)s[i]) return false;
        return true;
    }

    private static int FindLastAscii(byte[] data, string s)
    {
        for (int i = data.Length - s.Length; i >= 0; i--)
            if (MatchAscii(data, i, s)) return i;
        return -1;
    }

    private static int FindAsciiFrom(byte[] data, int start, string s)
    {
        for (int i = Math.Max(0, start); i <= data.Length - s.Length; i++)
            if (MatchAscii(data, i, s)) return i;
        return -1;
    }
}

public static class ExcelSheetPdfMerger
{
    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

    public static int GetProcessIdForHwnd(long hwnd)
    {
        try
        {
            uint pid = 0;
            GetWindowThreadProcessId(new IntPtr(hwnd), out pid);
            return (int)pid;
        }
        catch { return 0; }
    }

    private sealed class SheetPageEntry
    {
        public string WorkbookName;
        public string SheetName;
        public int InputIndex;
        public SPdfDoc SourceDoc;
        public int SourcePageObjNum;
        public long EstimatedBytes;
    }

    private sealed class LoadedSheet
    {
        public ExcelSheetPdfInput Input;
        public SPdfDoc Doc;
        public List<int> PageObjNums = new List<int>();
        public int DroppedBlankPages = 0;
        public long EstimatedBytes = 0;
    }

    public static ExcelSheetPdfResult MergeAndSplit(string outDir, string baseName, List<ExcelSheetPdfInput> inputs, ExcelSheetPdfOptions opt)
    {
        if (opt == null) opt = new ExcelSheetPdfOptions();
        ExcelSheetPdfResult result = new ExcelSheetPdfResult();
        if (!Directory.Exists(outDir)) Directory.CreateDirectory(outDir);

        List<LoadedSheet> loaded = new List<LoadedSheet>();
        for (int i = 0; i < inputs.Count; i++)
        {
            ExcelSheetPdfInput inp = inputs[i];
            if (inp == null) continue;
            if (!string.Equals(inp.Status, "OK", StringComparison.Ordinal) || string.IsNullOrEmpty(inp.TempPdfPath) || !File.Exists(inp.TempPdfPath))
            {
                result.SkippedSheetCount++;
                ExcelSheetPdfIndexRow skipRow = new ExcelSheetPdfIndexRow();
                skipRow.PdfFileName = "";
                skipRow.WorkbookName = inp.WorkbookName ?? "";
                skipRow.SheetName = inp.SheetName ?? "";
                skipRow.StartPage = 0;
                skipRow.PageCount = 0;
                skipRow.RawSizeKB = Math.Round(inp.RawBytes / 1024.0, 1);
                skipRow.Status = string.IsNullOrEmpty(inp.Status) ? "スキップ" : inp.Status;
                result.IndexRows.Add(skipRow);
                continue;
            }

            try
            {
                byte[] pdfBytes = File.ReadAllBytes(inp.TempPdfPath);
                inp.RawBytes = pdfBytes.Length;
                result.TotalRawBytes += pdfBytes.Length;
                SPdfDoc doc = SPdfDoc.Load(pdfBytes);

                int optImgs = OptimizeDoc(doc, opt);
                result.OptimizedImageCount += optImgs;

                List<int> pageNums = CollectPageObjNums(doc);
                List<int> keptPages = new List<int>();
                int dropped = 0;
                if (opt.DropBlankPages && pageNums.Count > 1)
                {
                    for (int p = 0; p < pageNums.Count; p++)
                    {
                        if (IsPageBlank(doc, pageNums[p])) dropped++;
                        else keptPages.Add(pageNums[p]);
                    }
                    if (keptPages.Count == 0 && pageNums.Count > 0)
                    {
                        keptPages.Add(pageNums[0]);
                        dropped = pageNums.Count - 1;
                    }
                }
                else
                {
                    keptPages.AddRange(pageNums);
                }

                result.DroppedBlankPageCount += dropped;
                LoadedSheet ls = new LoadedSheet();
                ls.Input = inp;
                ls.Doc = doc;
                ls.PageObjNums = keptPages;
                ls.DroppedBlankPages = dropped;
                ls.EstimatedBytes = EstimateDocStreamBytes(doc);
                loaded.Add(ls);
                result.ExportedSheetCount++;
            }
            catch (Exception ex)
            {
                result.SkippedSheetCount++;
                ExcelSheetPdfIndexRow errRow = new ExcelSheetPdfIndexRow();
                errRow.PdfFileName = "";
                errRow.WorkbookName = inp.WorkbookName ?? "";
                errRow.SheetName = inp.SheetName ?? "";
                errRow.StartPage = 0;
                errRow.PageCount = 0;
                errRow.RawSizeKB = Math.Round(inp.RawBytes / 1024.0, 1);
                errRow.Status = "エラー: " + ex.Message;
                result.IndexRows.Add(errRow);
            }
        }

        // Flatten to page entries
        List<SheetPageEntry> allEntries = new List<SheetPageEntry>();
        for (int i = 0; i < loaded.Count; i++)
        {
            LoadedSheet ls = loaded[i];
            long perPageEst = ls.PageObjNums.Count > 0 ? Math.Max(4096, ls.EstimatedBytes / ls.PageObjNums.Count) : 4096;
            for (int p = 0; p < ls.PageObjNums.Count; p++)
            {
                SheetPageEntry e = new SheetPageEntry();
                e.WorkbookName = ls.Input.WorkbookName ?? "";
                e.SheetName = ls.Input.SheetName ?? "";
                e.InputIndex = i;
                e.SourceDoc = ls.Doc;
                e.SourcePageObjNum = ls.PageObjNums[p];
                e.EstimatedBytes = perPageEst;
                allEntries.Add(e);
            }
        }

        // Build parts respecting MaxPages and MaxSizeMB
        int maxPages = opt.MaxPages > 0 ? opt.MaxPages : int.MaxValue;
        long maxBytes = opt.MaxSizeMB > 0 ? (long)(opt.MaxSizeMB * 1024.0 * 1024.0) : long.MaxValue;

        List<List<SheetPageEntry>> partsEntries = new List<List<SheetPageEntry>>();
        List<byte[]> partsBytes = new List<byte[]>();

        int idx = 0;
        while (idx < allEntries.Count)
        {
            int take = Math.Min(maxPages, allEntries.Count - idx);
            if (take < 1) take = 1;

            // If we have size limit, trim take if needed
            List<SheetPageEntry> slice = allEntries.GetRange(idx, take);
            int dedupCount = 0;
            byte[] built = BuildPartPdf(slice, out dedupCount);

            if (maxBytes < long.MaxValue && built.Length > maxBytes && slice.Count > 1)
            {
                // Binary search largest count <= take that fits in maxBytes (minimum 1)
                int lo = 1;
                int hi = slice.Count - 1;
                int best = 1;
                byte[] bestBytes = null;
                int bestDedup = 0;
                while (lo <= hi)
                {
                    int mid = (lo + hi) / 2;
                    int dTmp = 0;
                    byte[] cand = BuildPartPdf(allEntries.GetRange(idx, mid), out dTmp);
                    if (cand.Length <= maxBytes)
                    {
                        best = mid;
                        bestBytes = cand;
                        bestDedup = dTmp;
                        lo = mid + 1;
                    }
                    else
                    {
                        hi = mid - 1;
                    }
                }
                if (bestBytes == null)
                {
                    bestBytes = BuildPartPdf(allEntries.GetRange(idx, 1), out bestDedup);
                    best = 1;
                }
                slice = allEntries.GetRange(idx, best);
                built = bestBytes;
                dedupCount = bestDedup;
            }

            result.DedupedStreamCount += dedupCount;
            partsEntries.Add(slice);
            partsBytes.Add(built);
            idx += slice.Count;
        }

        // Write PDF files & populate index rows
        bool multi = partsBytes.Count > 1;
        for (int p = 0; p < partsBytes.Count; p++)
        {
            string fileName = multi
                ? string.Format(CultureInfo.InvariantCulture, "{0}_part{1:D2}.pdf", baseName, p + 1)
                : baseName + ".pdf";
            string fullPath = Path.Combine(outDir, fileName);
            File.WriteAllBytes(fullPath, partsBytes[p]);
            result.WrittenPdfPaths.Add(fullPath);
            result.TotalOutputBytes += partsBytes[p].Length;
            result.TotalPages += partsEntries[p].Count;

            // Group consecutive entries by InputIndex for index CSV
            List<SheetPageEntry> pe = partsEntries[p];
            int k = 0;
            while (k < pe.Count)
            {
                int inIdx = pe[k].InputIndex;
                int startPage = k + 1;
                int count = 0;
                while (k < pe.Count && pe[k].InputIndex == inIdx)
                {
                    count++;
                    k++;
                }
                LoadedSheet ls = loaded[inIdx];
                ExcelSheetPdfIndexRow row = new ExcelSheetPdfIndexRow();
                row.PdfFileName = fileName;
                row.WorkbookName = ls.Input.WorkbookName ?? "";
                row.SheetName = ls.Input.SheetName ?? "";
                row.StartPage = startPage;
                row.PageCount = count;
                row.RawSizeKB = Math.Round(ls.Input.RawBytes / 1024.0, 1);
                string st = "OK";
                if (!string.IsNullOrEmpty(ls.Input.Note)) st += "（" + ls.Input.Note + "）";
                if (ls.DroppedBlankPages > 0) st += "（空白" + ls.DroppedBlankPages.ToString(CultureInfo.InvariantCulture) + "頁除外）";
                row.Status = st;
                result.IndexRows.Add(row);
            }
        }

        // Write sheets_pdf_index.csv (UTF-8 BOM) using baseName prefix
        string csvFileName = "sheets_pdf_index.csv";
        if (!string.IsNullOrEmpty(baseName))
        {
            if (baseName.EndsWith("_sheets_all", StringComparison.OrdinalIgnoreCase))
                csvFileName = baseName.Substring(0, baseName.Length - "_sheets_all".Length) + "_sheets_pdf_index.csv";
            else if (!string.Equals(baseName, "sheets_all", StringComparison.OrdinalIgnoreCase))
                csvFileName = baseName + "_index.csv";
        }
        string csvPath = Path.Combine(outDir, csvFileName);
        StringBuilder sb = new StringBuilder();
        sb.AppendLine("PDFファイル,ブック名,シート名,開始ページ,ページ数,元PDFサイズKB,状態");
        for (int i = 0; i < result.IndexRows.Count; i++)
        {
            ExcelSheetPdfIndexRow r = result.IndexRows[i];
            sb.Append(CsvEsc(r.PdfFileName)).Append(',')
              .Append(CsvEsc(r.WorkbookName)).Append(',')
              .Append(CsvEsc(r.SheetName)).Append(',')
              .Append(r.StartPage.ToString(CultureInfo.InvariantCulture)).Append(',')
              .Append(r.PageCount.ToString(CultureInfo.InvariantCulture)).Append(',')
              .Append(r.RawSizeKB.ToString("0.0", CultureInfo.InvariantCulture)).Append(',')
              .AppendLine(CsvEsc(r.Status));
        }
        File.WriteAllText(csvPath, sb.ToString(), new UTF8Encoding(true));
        result.IndexCsvPath = csvPath;
        return result;
    }

    private static string CsvEsc(string s)
    {
        if (s == null) return "";
        if (s.IndexOfAny(new char[] { ',', '"', '\r', '\n' }) >= 0)
            return "\"" + s.Replace("\"", "\"\"") + "\"";
        return s;
    }

    private static long EstimateDocStreamBytes(SPdfDoc doc)
    {
        long total = 4096;
        foreach (KeyValuePair<int, SPdfObj> kv in doc.Objects)
        {
            SPdfStream stm = kv.Value as SPdfStream;
            if (stm != null && stm.Data != null) total += stm.Data.Length;
        }
        return total;
    }

    private static List<int> CollectPageObjNums(SPdfDoc doc)
    {
        List<int> pages = new List<int>();
        SPdfRef rootRef = doc.Trailer.Get("Root") as SPdfRef;
        if (rootRef == null) return pages;
        SPdfDict catalog = doc.Resolve(rootRef) as SPdfDict;
        if (catalog == null) return pages;
        SPdfRef pagesRef = catalog.Get("Pages") as SPdfRef;
        if (pagesRef == null) return pages;

        SPdfDict inherited = new SPdfDict();
        WalkPagesTree(doc, pagesRef.ObjNum, inherited, pages, new HashSet<int>());
        return pages;
    }

    private static void WalkPagesTree(SPdfDoc doc, int nodeObjNum, SPdfDict inherited, List<int> outPages, HashSet<int> visited)
    {
        if (visited.Contains(nodeObjNum)) return;
        visited.Add(nodeObjNum);
        SPdfDict node = doc.GetObject(nodeObjNum) as SPdfDict;
        if (node == null) return;

        SPdfName typeName = node.Get("Type") as SPdfName;
        string t = typeName != null ? typeName.Name : "";

        SPdfDict curInh = new SPdfDict();
        string[] inhKeys = new string[] { "Resources", "MediaBox", "CropBox", "Rotate" };
        for (int i = 0; i < inhKeys.Length; i++)
        {
            SPdfObj v = node.Get(inhKeys[i]) ?? inherited.Get(inhKeys[i]);
            if (v != null) curInh.Set(inhKeys[i], v);
        }

        if (t == "Page")
        {
            for (int i = 0; i < inhKeys.Length; i++)
            {
                if (node.Get(inhKeys[i]) == null && curInh.Get(inhKeys[i]) != null)
                    node.Set(inhKeys[i], curInh.Get(inhKeys[i]));
            }
            outPages.Add(nodeObjNum);
            return;
        }

        SPdfArray kids = doc.Resolve(node.Get("Kids")) as SPdfArray;
        if (kids != null)
        {
            for (int i = 0; i < kids.Items.Count; i++)
            {
                SPdfRef kr = kids.Items[i] as SPdfRef;
                if (kr != null) WalkPagesTree(doc, kr.ObjNum, curInh, outPages, visited);
            }
        }
    }

    private static bool IsPageBlank(SPdfDoc doc, int pageObjNum)
    {
        try
        {
            SPdfDict page = doc.GetObject(pageObjNum) as SPdfDict;
            if (page == null) return false;
            SPdfObj contentsObj = page.Get("Contents");
            if (contentsObj == null) return true;

            List<SPdfStream> streams = new List<SPdfStream>();
            SPdfObj resolved = doc.Resolve(contentsObj);
            if (resolved is SPdfStream) streams.Add((SPdfStream)resolved);
            else if (resolved is SPdfArray)
            {
                SPdfArray arr = (SPdfArray)resolved;
                for (int i = 0; i < arr.Items.Count; i++)
                {
                    SPdfStream s = doc.Resolve(arr.Items[i]) as SPdfStream;
                    if (s != null) streams.Add(s);
                }
            }
            if (streams.Count == 0) return true;

            StringBuilder combined = new StringBuilder();
            for (int i = 0; i < streams.Count; i++)
            {
                byte[] dec = SPdfDoc.DecodeStream(streams[i]);
                combined.Append(Encoding.GetEncoding("iso-8859-1").GetString(dec));
                combined.Append('\n');
            }
            string cs = combined.ToString();
            if (string.IsNullOrWhiteSpace(cs)) return true;

            // Keep page if it draws any text or any XObject (image/form)
            if (HasPdfOperator(cs, "Tj") || HasPdfOperator(cs, "TJ") ||
                HasPdfOperator(cs, "'") || HasPdfOperator(cs, "\"") ||
                HasPdfOperator(cs, "Do"))
                return false;
            return true;
        }
        catch
        {
            return false;
        }
    }

    private static bool HasPdfOperator(string cs, string op)
    {
        int idx = 0;
        while ((idx = cs.IndexOf(op, idx, StringComparison.Ordinal)) >= 0)
        {
            bool leftOk = (idx == 0) || IsOpBoundary(cs[idx - 1]);
            int end = idx + op.Length;
            bool rightOk = (end >= cs.Length) || IsOpBoundary(cs[end]);
            if (leftOk && rightOk) return true;
            idx = end;
        }
        return false;
    }

    private static bool IsOpBoundary(char c)
    {
        return c == ' ' || c == '\t' || c == '\r' || c == '\n' || c == ')' || c == ']' || c == '>';
    }

    private static int OptimizeDoc(SPdfDoc doc, ExcelSheetPdfOptions opt)
    {
        int optimizedImages = 0;
        List<int> ids = new List<int>(doc.Objects.Keys);

        for (int i = 0; i < ids.Count; i++)
        {
            SPdfStream stm = doc.Objects[ids[i]] as SPdfStream;
            if (stm == null || stm.Data == null || stm.Data.Length == 0) continue;

            // 1. Compress uncompressed streams > 64 bytes
            if (stm.Dict.Get("Filter") == null && stm.Data.Length > 64)
            {
                try
                {
                    byte[] compressed = SPdfDoc.FlateCompress(stm.Data);
                    if (compressed.Length < stm.Data.Length)
                    {
                        stm.Data = compressed;
                        stm.Dict.Set("Filter", new SPdfName("FlateDecode"));
                        stm.Dict.Set("Length", new SPdfInt(compressed.Length));
                    }
                }
                catch { }
            }

            // 2. Optimize large raster FlateDecode Image XObjects
            if (!opt.OptimizeImages) continue;
            try
            {
                SPdfName sub = stm.Dict.Get("Subtype") as SPdfName;
                if (sub == null || sub.Name != "Image") continue;
                SPdfBool imgMask = stm.Dict.Get("ImageMask") as SPdfBool;
                if (imgMask != null && imgMask.Value) continue;
                SPdfName filt = stm.Dict.Get("Filter") as SPdfName;
                if (filt == null || filt.Name != "FlateDecode") continue;

                SPdfInt wObj = stm.Dict.Get("Width") as SPdfInt;
                SPdfInt hObj = stm.Dict.Get("Height") as SPdfInt;
                SPdfInt bpcObj = stm.Dict.Get("BitsPerComponent") as SPdfInt;
                SPdfName csObj = doc.Resolve(stm.Dict.Get("ColorSpace")) as SPdfName;
                if (wObj == null || hObj == null || bpcObj == null || csObj == null) continue;
                if (bpcObj.Value != 8) continue;

                int w = (int)wObj.Value;
                int h = (int)hObj.Value;
                int channels = csObj.Name == "DeviceRGB" ? 3 : (csObj.Name == "DeviceGray" ? 1 : 0);
                if (channels == 0 || w < 64 || h < 64) continue;

                bool oversize = (opt.MaxImageWidthPx > 0 && w > opt.MaxImageWidthPx);
                if (stm.Data.Length < 16384 && !oversize) continue;

                // Inspect SMask (Excel 16.0 emits all-255 opaque SMask for PNGs!)
                bool hasRealTransparency = false;
                bool removeOpaqueSMask = false;
                long smaskBytesSaved = 0;
                SPdfObj smaskObj = stm.Dict.Get("SMask");
                if (smaskObj != null)
                {
                    SPdfStream smStm = doc.Resolve(smaskObj) as SPdfStream;
                    if (smStm != null)
                    {
                        byte[] alpha = SPdfDoc.DecodeStream(smStm);
                        bool allOpaque = (alpha != null && alpha.Length == w * h);
                        if (allOpaque)
                        {
                            for (int a = 0; a < alpha.Length; a++)
                            {
                                if (alpha[a] != 255) { allOpaque = false; break; }
                            }
                        }
                        if (allOpaque)
                        {
                            removeOpaqueSMask = true;
                            smaskBytesSaved = smStm.Data.Length;
                        }
                        else
                        {
                            hasRealTransparency = true;
                        }
                    }
                    else
                    {
                        hasRealTransparency = true;
                    }
                }

                byte[] pixels = SPdfDoc.DecodeStream(stm);
                if (pixels == null || pixels.Length != w * h * channels) continue;

                int newW = w;
                int newH = h;
                if (!hasRealTransparency && opt.MaxImageWidthPx > 0 && w > opt.MaxImageWidthPx)
                {
                    newW = opt.MaxImageWidthPx;
                    newH = Math.Max(1, (int)Math.Round(h * ((double)newW / (double)w)));
                }

                byte[] jpeg = EncodeRawPixelsToJpeg(pixels, w, h, channels, newW, newH, opt.JpegQuality);
                if (jpeg != null && jpeg.Length < stm.Data.Length + smaskBytesSaved)
                {
                    stm.Data = jpeg;
                    stm.Dict.Set("Filter", new SPdfName("DCTDecode"));
                    stm.Dict.Set("ColorSpace", new SPdfName("DeviceRGB"));
                    stm.Dict.Set("BitsPerComponent", new SPdfInt(8));
                    stm.Dict.Set("Width", new SPdfInt(newW));
                    stm.Dict.Set("Height", new SPdfInt(newH));
                    stm.Dict.Set("Length", new SPdfInt(jpeg.Length));
                    stm.Dict.Remove("DecodeParms");
                    if (removeOpaqueSMask) stm.Dict.Remove("SMask");
                    optimizedImages++;
                }
            }
            catch { }
        }

        return optimizedImages;
    }

    private static byte[] EncodeRawPixelsToJpeg(byte[] pixels, int w, int h, int channels, int outW, int outH, int quality)
    {
        if (quality < 30) quality = 30;
        if (quality > 98) quality = 98;

        using (Bitmap src = new Bitmap(w, h, PixelFormat.Format24bppRgb))
        {
            BitmapData bd = src.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.WriteOnly, PixelFormat.Format24bppRgb);
            try
            {
                int stride = bd.Stride;
                byte[] rowBuf = new byte[stride];
                for (int y = 0; y < h; y++)
                {
                    int srcRow = y * w * channels;
                    if (channels == 3)
                    {
                        for (int x = 0; x < w; x++)
                        {
                            // PDF is RGB, GDI+ Format24bppRgb is BGR
                            rowBuf[x * 3 + 0] = pixels[srcRow + x * 3 + 2];
                            rowBuf[x * 3 + 1] = pixels[srcRow + x * 3 + 1];
                            rowBuf[x * 3 + 2] = pixels[srcRow + x * 3 + 0];
                        }
                    }
                    else
                    {
                        for (int x = 0; x < w; x++)
                        {
                            byte g = pixels[srcRow + x];
                            rowBuf[x * 3 + 0] = g;
                            rowBuf[x * 3 + 1] = g;
                            rowBuf[x * 3 + 2] = g;
                        }
                    }
                    Marshal.Copy(rowBuf, 0, IntPtr.Add(bd.Scan0, y * stride), stride);
                }
            }
            finally
            {
                src.UnlockBits(bd);
            }

            Bitmap target = src;
            Bitmap resized = null;
            try
            {
                if (outW != w || outH != h)
                {
                    resized = new Bitmap(outW, outH, PixelFormat.Format24bppRgb);
                    using (Graphics g = Graphics.FromImage(resized))
                    {
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g.SmoothingMode = SmoothingMode.HighQuality;
                        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                        g.DrawImage(src, 0, 0, outW, outH);
                    }
                    target = resized;
                }

                ImageCodecInfo jpgCodec = null;
                ImageCodecInfo[] codecs = ImageCodecInfo.GetImageEncoders();
                for (int i = 0; i < codecs.Length; i++)
                {
                    if (codecs[i].FormatID == ImageFormat.Jpeg.Guid) { jpgCodec = codecs[i]; break; }
                }
                if (jpgCodec == null) return null;

                using (EncoderParameters ep = new EncoderParameters(1))
                using (MemoryStream ms = new MemoryStream())
                {
                    ep.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, (long)quality);
                    target.Save(ms, jpgCodec, ep);
                    return ms.ToArray();
                }
            }
            finally
            {
                if (resized != null) resized.Dispose();
            }
        }
    }

    private static byte[] BuildPartPdf(List<SheetPageEntry> entries, out int dedupedStreams)
    {
        dedupedStreams = 0;
        SPdfDoc outDoc = new SPdfDoc();

        // Reserve 1: Catalog, 2: Pages, 3: Outlines
        SPdfDict catalog = new SPdfDict();
        catalog.Set("Type", new SPdfName("Catalog"));
        catalog.Set("Pages", new SPdfRef(2, 0));
        catalog.Set("Outlines", new SPdfRef(3, 0));
        catalog.Set("PageMode", new SPdfName("UseOutlines"));
        outDoc.Objects[1] = catalog;

        SPdfDict pagesDict = new SPdfDict();
        pagesDict.Set("Type", new SPdfName("Pages"));
        SPdfArray kidsArr = new SPdfArray();
        pagesDict.Set("Kids", kidsArr);
        outDoc.Objects[2] = pagesDict;

        SPdfDict outlinesDict = new SPdfDict();
        outlinesDict.Set("Type", new SPdfName("Outlines"));
        outDoc.Objects[3] = outlinesDict;


        Dictionary<SPdfDoc, Dictionary<int, int>> docObjMaps = new Dictionary<SPdfDoc, Dictionary<int, int>>();
        Dictionary<string, int> streamDedupMap = new Dictionary<string, int>(StringComparer.Ordinal);
        List<int> finalPageObjNums = new List<int>();

        using (SHA256 sha = SHA256.Create())
        {
            for (int i = 0; i < entries.Count; i++)
            {
                SheetPageEntry e = entries[i];
                Dictionary<int, int> objMap;
                if (!docObjMaps.TryGetValue(e.SourceDoc, out objMap))
                {
                    objMap = new Dictionary<int, int>();
                    docObjMaps[e.SourceDoc] = objMap;
                }

                int newPageId = ImportPageObject(e.SourceDoc, e.SourcePageObjNum, outDoc, objMap, streamDedupMap, sha, ref dedupedStreams);
                finalPageObjNums.Add(newPageId);
                kidsArr.Items.Add(new SPdfRef(newPageId, 0));
            }
        }

        pagesDict.Set("Count", new SPdfInt(finalPageObjNums.Count));
        BuildHierarchicalOutlines(outDoc, outlinesDict, entries, finalPageObjNums);
        outDoc.Trailer.Set("Root", new SPdfRef(1, 0));
        return outDoc.SaveBytes();
    }

    private static int ImportPageObject(
        SPdfDoc srcDoc, int srcPageId, SPdfDoc dstDoc,
        Dictionary<int, int> objMap, Dictionary<string, int> streamDedupMap,
        SHA256 sha, ref int dedupCount)
    {
        SPdfDict srcPage = srcDoc.GetObject(srcPageId) as SPdfDict;
        int newPageId = dstDoc.AllocateObjNum();
        objMap[srcPageId] = newPageId;

        SPdfDict newPage = new SPdfDict();
        if (srcPage != null)
        {
            for (int i = 0; i < srcPage.Keys.Count; i++)
            {
                string k = srcPage.Keys[i];
                if (k == "Parent" || k == "StructParents" || k == "B") continue;
                SPdfObj v = srcPage.Get(k);
                if (v == null) continue;
                newPage.Set(k, CloneAndRemap(srcDoc, v, dstDoc, objMap, streamDedupMap, sha, ref dedupCount));
            }
        }
        newPage.Set("Type", new SPdfName("Page"));
        newPage.Set("Parent", new SPdfRef(2, 0));
        dstDoc.Objects[newPageId] = newPage;
        return newPageId;
    }

    private static int ImportIndirectObject(
        SPdfDoc srcDoc, int srcObjId, SPdfDoc dstDoc,
        Dictionary<int, int> objMap, Dictionary<string, int> streamDedupMap,
        SHA256 sha, ref int dedupCount)
    {
        int existing;
        if (objMap.TryGetValue(srcObjId, out existing)) return existing;

        SPdfObj srcObj = srcDoc.GetObject(srcObjId);
        if (srcObj == null)
        {
            int nullId = dstDoc.AddObject(SPdfNull.Instance);
            objMap[srcObjId] = nullId;
            return nullId;
        }

        // Deduplicate self-contained large streams (>= 4096 bytes, no indirect refs in dict)
        SPdfStream srcStm = srcObj as SPdfStream;
        if (srcStm != null && srcStm.Data != null && srcStm.Data.Length >= 4096 && !DictContainsRef(srcStm.Dict))
        {
            string key = ComputeStreamHash(srcStm, sha);
            int dupId;
            if (streamDedupMap.TryGetValue(key, out dupId))
            {
                objMap[srcObjId] = dupId;
                dedupCount++;
                return dupId;
            }
            int newId = dstDoc.AllocateObjNum();
            objMap[srcObjId] = newId;
            SPdfStream clonedStm = new SPdfStream();
            clonedStm.Dict = (SPdfDict)CloneAndRemap(srcDoc, srcStm.Dict, dstDoc, objMap, streamDedupMap, sha, ref dedupCount);
            clonedStm.Data = srcStm.Data;
            dstDoc.Objects[newId] = clonedStm;
            streamDedupMap[key] = newId;
            return newId;
        }

        int allocId = dstDoc.AllocateObjNum();
        objMap[srcObjId] = allocId;
        dstDoc.Objects[allocId] = CloneAndRemap(srcDoc, srcObj, dstDoc, objMap, streamDedupMap, sha, ref dedupCount);
        return allocId;
    }

    private static bool DictContainsRef(SPdfObj obj)
    {
        if (obj is SPdfRef) return true;
        if (obj is SPdfArray)
        {
            SPdfArray a = (SPdfArray)obj;
            for (int i = 0; i < a.Items.Count; i++) if (DictContainsRef(a.Items[i])) return true;
        }
        else if (obj is SPdfDict)
        {
            SPdfDict d = (SPdfDict)obj;
            for (int i = 0; i < d.Keys.Count; i++) if (DictContainsRef(d.Get(d.Keys[i]))) return true;
        }
        return false;
    }

    private static string ComputeStreamHash(SPdfStream stm, SHA256 sha)
    {
        using (MemoryStream ms = new MemoryStream())
        {
            stm.Dict.WriteTo(ms);
            ms.WriteByte(0);
            ms.Write(stm.Data, 0, stm.Data.Length);
            byte[] h = sha.ComputeHash(ms.ToArray());
            return Convert.ToBase64String(h);
        }
    }

    private static SPdfObj CloneAndRemap(
        SPdfDoc srcDoc, SPdfObj obj, SPdfDoc dstDoc,
        Dictionary<int, int> objMap, Dictionary<string, int> streamDedupMap,
        SHA256 sha, ref int dedupCount)
    {
        if (obj == null || obj is SPdfNull) return SPdfNull.Instance;
        if (obj is SPdfBool) return new SPdfBool(((SPdfBool)obj).Value);
        if (obj is SPdfInt) return new SPdfInt(((SPdfInt)obj).Value);
        if (obj is SPdfReal) return new SPdfReal(((SPdfReal)obj).Value);
        if (obj is SPdfName) return new SPdfName(((SPdfName)obj).Name);
        if (obj is SPdfString)
        {
            SPdfString s = (SPdfString)obj;
            return new SPdfString(s.Bytes, s.IsHex);
        }
        if (obj is SPdfRef)
        {
            int newId = ImportIndirectObject(srcDoc, ((SPdfRef)obj).ObjNum, dstDoc, objMap, streamDedupMap, sha, ref dedupCount);
            return new SPdfRef(newId, 0);
        }
        if (obj is SPdfArray)
        {
            SPdfArray srcArr = (SPdfArray)obj;
            SPdfArray dstArr = new SPdfArray();
            for (int i = 0; i < srcArr.Items.Count; i++)
                dstArr.Items.Add(CloneAndRemap(srcDoc, srcArr.Items[i], dstDoc, objMap, streamDedupMap, sha, ref dedupCount));
            return dstArr;
        }
        if (obj is SPdfDict)
        {
            SPdfDict srcDict = (SPdfDict)obj;
            SPdfDict dstDict = new SPdfDict();
            for (int i = 0; i < srcDict.Keys.Count; i++)
            {
                string k = srcDict.Keys[i];
                dstDict.Set(k, CloneAndRemap(srcDoc, srcDict.Get(k), dstDoc, objMap, streamDedupMap, sha, ref dedupCount));
            }
            return dstDict;
        }
        if (obj is SPdfStream)
        {
            SPdfStream srcStm = (SPdfStream)obj;
            SPdfStream dstStm = new SPdfStream();
            dstStm.Dict = (SPdfDict)CloneAndRemap(srcDoc, srcStm.Dict, dstDoc, objMap, streamDedupMap, sha, ref dedupCount);
            dstStm.Data = srcStm.Data;
            return dstStm;
        }
        return SPdfNull.Instance;
    }

    private sealed class WbOutlineGroup
    {
        public string WorkbookName;
        public int FirstPageObjNum;
        public int ObjId;
        public List<SheetOutlineItem> Sheets = new List<SheetOutlineItem>();
    }

    private sealed class SheetOutlineItem
    {
        public string SheetName;
        public int FirstPageObjNum;
        public int ObjId;
    }

    private static void BuildHierarchicalOutlines(SPdfDoc doc, SPdfDict outlinesDict, List<SheetPageEntry> entries, List<int> pageObjNums)
    {
        List<WbOutlineGroup> groups = new List<WbOutlineGroup>();
        Dictionary<string, WbOutlineGroup> wbMap = new Dictionary<string, WbOutlineGroup>(StringComparer.OrdinalIgnoreCase);

        int prevInputIdx = -1;
        for (int i = 0; i < entries.Count; i++)
        {
            SheetPageEntry e = entries[i];
            if (e.InputIndex == prevInputIdx) continue;
            prevInputIdx = e.InputIndex;

            WbOutlineGroup grp;
            if (!wbMap.TryGetValue(e.WorkbookName, out grp))
            {
                grp = new WbOutlineGroup();
                grp.WorkbookName = e.WorkbookName;
                grp.FirstPageObjNum = pageObjNums[i];
                grp.ObjId = doc.AllocateObjNum();
                wbMap[e.WorkbookName] = grp;
                groups.Add(grp);
            }

            SheetOutlineItem si = new SheetOutlineItem();
            si.SheetName = e.SheetName;
            si.FirstPageObjNum = pageObjNums[i];
            si.ObjId = doc.AllocateObjNum();
            grp.Sheets.Add(si);
        }

        if (groups.Count == 0)
        {
            outlinesDict.Set("Count", new SPdfInt(0));
            return;
        }

        int totalVisible = 0;
        for (int g = 0; g < groups.Count; g++)
        {
            WbOutlineGroup grp = groups[g];
            SPdfDict wbDict = new SPdfDict();
            wbDict.Set("Title", SPdfString.FromUtf16Be(grp.WorkbookName));
            wbDict.Set("Parent", new SPdfRef(3, 0));
            wbDict.Set("F", new SPdfInt(2)); // Bold
            if (g > 0) wbDict.Set("Prev", new SPdfRef(groups[g - 1].ObjId, 0));
            if (g + 1 < groups.Count) wbDict.Set("Next", new SPdfRef(groups[g + 1].ObjId, 0));

            SPdfArray wbDest = new SPdfArray();
            wbDest.Items.Add(new SPdfRef(grp.FirstPageObjNum, 0));
            wbDest.Items.Add(new SPdfName("Fit"));
            wbDict.Set("Dest", wbDest);

            if (grp.Sheets.Count > 0)
            {
                wbDict.Set("First", new SPdfRef(grp.Sheets[0].ObjId, 0));
                wbDict.Set("Last", new SPdfRef(grp.Sheets[grp.Sheets.Count - 1].ObjId, 0));
                wbDict.Set("Count", new SPdfInt(grp.Sheets.Count));
                totalVisible += 1 + grp.Sheets.Count;

                for (int s = 0; s < grp.Sheets.Count; s++)
                {
                    SheetOutlineItem si = grp.Sheets[s];
                    SPdfDict sDict = new SPdfDict();
                    sDict.Set("Title", SPdfString.FromUtf16Be(si.SheetName));
                    sDict.Set("Parent", new SPdfRef(grp.ObjId, 0));
                    if (s > 0) sDict.Set("Prev", new SPdfRef(grp.Sheets[s - 1].ObjId, 0));
                    if (s + 1 < grp.Sheets.Count) sDict.Set("Next", new SPdfRef(grp.Sheets[s + 1].ObjId, 0));

                    SPdfArray sDest = new SPdfArray();
                    sDest.Items.Add(new SPdfRef(si.FirstPageObjNum, 0));
                    sDest.Items.Add(new SPdfName("Fit"));
                    sDict.Set("Dest", sDest);
                    doc.Objects[si.ObjId] = sDict;
                }
            }
            else
            {
                totalVisible += 1;
            }
            doc.Objects[grp.ObjId] = wbDict;
        }

        outlinesDict.Set("First", new SPdfRef(groups[0].ObjId, 0));
        outlinesDict.Set("Last", new SPdfRef(groups[groups.Count - 1].ObjId, 0));
        outlinesDict.Set("Count", new SPdfInt(totalVisible));
    }
}
"@

Add-Type -TypeDefinition $excelSheetPdfCs -Language CSharp -ReferencedAssemblies @("System.Drawing", "System.IO.Compression")

function Get-SheetEffectiveBounds {
    param(
        $Worksheet
    )
    $minR = [int]::MaxValue
    $minC = [int]::MaxValue
    $maxR = 0
    $maxC = 0

    $cells = $null
    $fLastR = $null; $fLastC = $null; $fFirstR = $null; $fFirstC = $null
    try {
        $cells = $Worksheet.Cells
        try { $fLastR = $cells.Find("*", [Type]::Missing, -4163, 2, 1, 2, $false, $false, $false) } catch { $fLastR = $null }
        if ($null -ne $fLastR) {
            if ($fLastR.Row -gt $maxR) { $maxR = [int]$fLastR.Row }
            try { $fLastC = $cells.Find("*", [Type]::Missing, -4163, 2, 2, 2, $false, $false, $false) } catch { $fLastC = $null }
            if ($null -ne $fLastC -and $fLastC.Column -gt $maxC) { $maxC = [int]$fLastC.Column }
            try { $fFirstR = $cells.Find("*", [Type]::Missing, -4163, 2, 1, 1, $false, $false, $false) } catch { $fFirstR = $null }
            if ($null -ne $fFirstR -and $fFirstR.Row -lt $minR) { $minR = [int]$fFirstR.Row }
            try { $fFirstC = $cells.Find("*", [Type]::Missing, -4163, 2, 2, 1, $false, $false, $false) } catch { $fFirstC = $null }
            if ($null -ne $fFirstC -and $fFirstC.Column -lt $minC) { $minC = [int]$fFirstC.Column }
        }
    } finally {
        foreach ($o in @($fFirstC, $fFirstR, $fLastC, $fLastR, $cells)) {
            if ($null -ne $o) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch {} }
        }
    }

    $shapeCount = 0
    $shapes = $null
    try {
        $shapes = $Worksheet.Shapes
        if ($null -ne $shapes) {
            $cnt = [int]$shapes.Count
            for ($i = 1; $i -le $cnt; $i++) {
                $shp = $null; $tl = $null; $br = $null
                try {
                    $shp = $shapes.Item($i)
                    $vis = -1
                    try { $vis = [int]$shp.Visible } catch { $vis = -1 }
                    if ($vis -eq 0) { continue }
                    $shapeCount++
                    try {
                        $tl = $shp.TopLeftCell
                        if ($null -ne $tl) {
                            if ($tl.Row -lt $minR) { $minR = [int]$tl.Row }
                            if ($tl.Column -lt $minC) { $minC = [int]$tl.Column }
                            if ($tl.Row -gt $maxR) { $maxR = [int]$tl.Row }
                            if ($tl.Column -gt $maxC) { $maxC = [int]$tl.Column }
                        }
                    } catch {}
                    try {
                        $br = $shp.BottomRightCell
                        if ($null -ne $br) {
                            if ($br.Row -gt $maxR) { $maxR = [int]$br.Row }
                            if ($br.Column -gt $maxC) { $maxC = [int]$br.Column }
                        }
                    } catch {}
                } finally {
                    foreach ($o in @($br, $tl, $shp)) {
                        if ($null -ne $o) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch {} }
                    }
                }
            }
        }
    } catch {} finally {
        if ($null -ne $shapes) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($shapes) } catch {} }
    }

    $chartCount = 0
    $charts = $null
    try {
        $charts = $Worksheet.ChartObjects()
        if ($null -ne $charts) {
            $ccnt = [int]$charts.Count
            for ($i = 1; $i -le $ccnt; $i++) {
                $co = $null; $tl = $null; $br = $null
                try {
                    $co = $charts.Item($i)
                    $chartCount++
                    try {
                        $tl = $co.TopLeftCell
                        if ($null -ne $tl) {
                            if ($tl.Row -lt $minR) { $minR = [int]$tl.Row }
                            if ($tl.Column -lt $minC) { $minC = [int]$tl.Column }
                            if ($tl.Row -gt $maxR) { $maxR = [int]$tl.Row }
                            if ($tl.Column -gt $maxC) { $maxC = [int]$tl.Column }
                        }
                    } catch {}
                    try {
                        $br = $co.BottomRightCell
                        if ($null -ne $br) {
                            if ($br.Row -gt $maxR) { $maxR = [int]$br.Row }
                            if ($br.Column -gt $maxC) { $maxC = [int]$br.Column }
                        }
                    } catch {}
                } finally {
                    foreach ($o in @($br, $tl, $co)) {
                        if ($null -ne $o) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch {} }
                    }
                }
            }
        }
    } catch {} finally {
        if ($null -ne $charts) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($charts) } catch {} }
    }

    $hasVisual = ($shapeCount -gt 0 -or $chartCount -gt 0)
    $hasContent = ($maxR -gt 0 -and $maxC -gt 0)
    if ($hasContent) {
        if ($minR -eq [int]::MaxValue) { $minR = 1 }
        if ($minC -eq [int]::MaxValue) { $minC = 1 }
        if ($minR -le 3) { $minR = 1 } else { $minR = [Math]::Max(1, $minR - 1) }
        if ($minC -le 3) { $minC = 1 } else { $minC = [Math]::Max(1, $minC - 1) }
        $maxR = $maxR + 1
        $maxC = $maxC + 1
    }
    return [PSCustomObject]@{
        HasContent = $hasContent
        HasVisual  = $hasVisual
        ShapeCount = $shapeCount
        ChartCount = $chartCount
        MinRow     = $minR
        MinCol     = $minC
        MaxRow     = $maxR
        MaxCol     = $maxC
    }
}

function Invoke-ExcelSheetPdfExport {
    param(
        [array]$Files,
        [string]$Prefix = "",
        [string]$SrcDir,
        [string]$OutDir,
        [ExcelSheetPdfOptions]$SheetPdfOpt,
        [string]$LogOutPath,
        [System.Windows.Forms.Label]$StatusLabel = $null
    )

    if ($null -eq $SheetPdfOpt) { $SheetPdfOpt = New-Object ExcelSheetPdfOptions }
    $utf8BomLocal = New-Object System.Text.UTF8Encoding($true)
    $tempDir = Join-Path ([System.IO.Path]::GetTempPath()) ("excel_sheetpdf_" + [Guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $tempDir -Force | Out-Null

    $inputs = New-Object "System.Collections.Generic.List[ExcelSheetPdfInput]"
    $excel = $null
    $wbs = $null
    $pdfSeq = 0

    try {
        if ($StatusLabel) {
            $StatusLabel.Text = "有効シート全体PDF: Excelを起動しています..."
            [System.Windows.Forms.Application]::DoEvents()
        }
        $excelPid = 0
        $excel = New-Object -ComObject Excel.Application
        try { $excelPid = [ExcelSheetPdfMerger]::GetProcessIdForHwnd([long]$excel.Hwnd) } catch { $excelPid = 0 }
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        try { $excel.ScreenUpdating = $false } catch {}
        try { $excel.EnableEvents = $false } catch {}
        $wbs = $excel.Workbooks

        $srcNorm = $SrcDir.TrimEnd('\', '/')
        $fileIdx = 0
        foreach ($f in $Files) {
            $fileIdx++
            $wbName = $f.Name
            if ($f.FullName.StartsWith($srcNorm, [System.StringComparison]::OrdinalIgnoreCase) -and $f.FullName.Length -gt $srcNorm.Length + 1) {
                $rel = $f.FullName.Substring($srcNorm.Length).TrimStart('\', '/')
                if ($rel.IndexOf('\') -ge 0) { $wbName = $rel }
            }

            if ($StatusLabel) {
                $StatusLabel.Text = "有効シート全体PDF ($fileIdx/$($Files.Count)): $wbName"
                [System.Windows.Forms.Application]::DoEvents()
            }

            $wb = $null
            $sheets = $null
            try {
                $wb = $wbs.Open($f.FullName, 0, $true)
                $sheets = $wb.Sheets
                $sCount = [int]$sheets.Count
                for ($si = 1; $si -le $sCount; $si++) {
                    $ws = $null
                    try {
                        $ws = $sheets.Item($si)
                        $sheetName = [string]$ws.Name
                        $vis = -1
                        try { $vis = [int]$ws.Visible } catch { $vis = -1 }

                        if ($vis -ne -1 -and (-not $SheetPdfOpt.IncludeHiddenSheets)) {
                            $skipInp = New-Object ExcelSheetPdfInput
                            $skipInp.WorkbookName = $wbName
                            $skipInp.SheetName = $sheetName
                            $skipInp.Status = "スキップ（非表示シート）"
                            $inputs.Add($skipInp)
                            continue
                        }

                        $isChartSheet = $false
                        try {
                            $wsType = [int]$ws.Type
                            if ($wsType -eq -4109 -or $wsType -eq 3 -or $wsType -eq 4) { $isChartSheet = $true }
                        } catch { $isChartSheet = $false }

                        $note = ""
                        if (-not $isChartSheet) {
                            $bounds = Get-SheetEffectiveBounds -Worksheet $ws
                            if (-not $bounds.HasContent) {
                                $skipInp = New-Object ExcelSheetPdfInput
                                $skipInp.WorkbookName = $wbName
                                $skipInp.SheetName = $sheetName
                                $skipInp.Status = "スキップ（空シート）"
                                $inputs.Add($skipInp)
                                continue
                            }
                            if ($SheetPdfOpt.OnlyVisualSheets -and (-not $bounds.HasVisual)) {
                                $skipInp = New-Object ExcelSheetPdfInput
                                $skipInp.WorkbookName = $wbName
                                $skipInp.SheetName = $sheetName
                                $skipInp.Status = "スキップ（図形・画像・グラフなし）"
                                $inputs.Add($skipInp)
                                continue
                            }

                            $ps = $null; $wsCells = $null; $c1 = $null; $c2 = $null; $pr = $null
                            try {
                                $ps = $ws.PageSetup
                                $wsCells = $ws.Cells
                                $c1 = $wsCells.Item($bounds.MinRow, $bounds.MinCol)
                                $c2 = $wsCells.Item($bounds.MaxRow, $bounds.MaxCol)
                                $pr = $ws.Range($c1, $c2)
                                $addr = $pr.Address($true, $true)
                                $ps.PrintArea = $addr
                                $effW = [double]$pr.Width
                                $effH = [double]$pr.Height
                                if ($SheetPdfOpt.FitToOnePageWide) {
                                    if ($effW -gt 1600.0) {
                                        $pagesWide = [Math]::Max(2, [int][Math]::Ceiling($effW / 1100.0))
                                        try { $ps.Orientation = 2 } catch {}
                                        $ps.Zoom = $false
                                        $ps.FitToPagesWide = $pagesWide
                                        $ps.FitToPagesTall = $false
                                        $note = "横幅分割(" + $pagesWide + "列)"
                                    } else {
                                        if ($effW -gt 750.0 -and $effW -gt $effH) {
                                            try { $ps.Orientation = 2 } catch {}
                                        }
                                        $ps.Zoom = $false
                                        $ps.FitToPagesWide = 1
                                        $ps.FitToPagesTall = $false
                                    }
                                }
                            } catch {
                            } finally {
                                foreach ($o in @($pr, $c2, $c1, $wsCells, $ps)) {
                                    if ($null -ne $o) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch {} }
                                }
                            }
                        }

                        if ($vis -ne -1) {
                            try { $ws.Visible = -1 } catch {}
                        }
                        $pdfSeq++
                        $tmpPdf = Join-Path $tempDir ("sheet_" + $pdfSeq.ToString("D5") + ".pdf")
                        $ws.ExportAsFixedFormat(0, $tmpPdf, 0, $true, $false)

                        $okInp = New-Object ExcelSheetPdfInput
                        $okInp.WorkbookName = $wbName
                        $okInp.SheetName = $sheetName
                        $okInp.TempPdfPath = $tmpPdf
                        $okInp.RawBytes = if (Test-Path -LiteralPath $tmpPdf) { (Get-Item -LiteralPath $tmpPdf).Length } else { 0 }
                        $okInp.Status = "OK"
                        $okInp.Note = $note
                        $inputs.Add($okInp)
                    } catch {
                        $errInp = New-Object ExcelSheetPdfInput
                        $errInp.WorkbookName = $wbName
                        $errInp.SheetName = if ($sheetName) { $sheetName } else { "Sheet#$si" }
                        $errInp.Status = "エラー: " + $_.Exception.Message
                        $inputs.Add($errInp)
                    } finally {
                        if ($null -ne $ws) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws) } catch {} }
                    }
                }
            } catch {
                $errInp = New-Object ExcelSheetPdfInput
                $errInp.WorkbookName = $wbName
                $errInp.SheetName = "(ブック読込)"
                $errInp.Status = "エラー: " + $_.Exception.Message
                $inputs.Add($errInp)
            } finally {
                if ($null -ne $sheets) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($sheets) } catch {} }
                if ($null -ne $wb) {
                    try { $wb.Close($false) } catch {}
                    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) } catch {}
                }
            }
        }
    } finally {
        if ($null -ne $wbs) { try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($wbs) } catch {}; $wbs = $null }
        if ($null -ne $excel) {
            try { $excel.Quit() } catch {}
            try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) } catch {}
            $excel = $null
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        if ($excelPid -gt 0) {
            $waited = 0
            while ($waited -lt 1000) {
                if ($null -eq (Get-Process -Id $excelPid -ErrorAction SilentlyContinue)) { break }
                Start-Sleep -Milliseconds 100
                $waited += 100
            }
            if ($null -ne (Get-Process -Id $excelPid -ErrorAction SilentlyContinue)) {
                try { Stop-Process -Id $excelPid -Force -ErrorAction SilentlyContinue } catch {}
            }
        }
    }

    try {
        if ($StatusLabel) {
            $StatusLabel.Text = "有効シート全体PDF: 結合・軽量化・しおり作成中..."
            [System.Windows.Forms.Application]::DoEvents()
        }
        $safePfx = Sanitize-FileNamePart -Name $Prefix
        $pdfBaseName = if (-not [string]::IsNullOrEmpty($safePfx)) { $safePfx + "_sheets_all" } else { "sheets_all" }
        $res = [ExcelSheetPdfMerger]::MergeAndSplit($OutDir, $pdfBaseName, $inputs, $SheetPdfOpt)
        if ($LogOutPath) {
            $rawKB = [Math]::Round($res.TotalRawBytes / 1024.0, 1)
            $outKB = [Math]::Round($res.TotalOutputBytes / 1024.0, 1)
            $pdfNames = ($res.WrittenPdfPaths | ForEach-Object { Split-Path -Leaf $_ }) -join ", "
            $line = "有効シート全体PDF: 出力シート $($res.ExportedSheetCount) 件 / スキップ $($res.SkippedSheetCount) 件 / 総ページ $($res.TotalPages) 頁 (空白除外 $($res.DroppedBlankPageCount) 頁) / 容量 " + $rawKB + "KB -> " + $outKB + "KB (画像最適化 $($res.OptimizedImageCount) 件, 重複削減 $($res.DedupedStreamCount) 件) / PDF $($res.WrittenPdfPaths.Count) ファイル" + $(if ($pdfNames) { " ($pdfNames)" } else { "" })
            [System.IO.File]::AppendAllText($LogOutPath, $line + "`r`n", $utf8BomLocal)
        }
        return $res
    } finally {
        try { if (Test-Path -LiteralPath $tempDir) { Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue } } catch {}
    }
}


# ===== 画像の上に重なった図形の合成（ハイブリッド: Excel COM CopyPicture → 失敗時 C# 合成） =====
function Get-OverlayCoverRange {
    param($Worksheet, [double]$L, [double]$T, [double]$R, [double]$B)
    if ($L -lt 0) { $L = 0 }
    if ($T -lt 0) { $T = 0 }
    $colStartIdx = 1
    while ($colStartIdx -lt 16384) {
        $cell = $Worksheet.Cells.Item(1, $colStartIdx)
        if (([double]$cell.Left + [double]$cell.Width) -gt $L + 0.01) { break }
        $colStartIdx++
    }
    $colEndIdx = $colStartIdx
    while ($colEndIdx -lt 16384) {
        $cell = $Worksheet.Cells.Item(1, $colEndIdx)
        if (([double]$cell.Left + [double]$cell.Width) -ge $R - 0.01) { break }
        $colEndIdx++
    }
    $rowStartIdx = 1
    while ($rowStartIdx -lt 1048576) {
        $cell = $Worksheet.Cells.Item($rowStartIdx, 1)
        if (([double]$cell.Top + [double]$cell.Height) -gt $T + 0.01) { break }
        $rowStartIdx++
    }
    $rowEndIdx = $rowStartIdx
    while ($rowEndIdx -lt 1048576) {
        $cell = $Worksheet.Cells.Item($rowEndIdx, 1)
        if (([double]$cell.Top + [double]$cell.Height) -ge $B - 0.01) { break }
        $rowEndIdx++
    }
    return ,($Worksheet.Range($Worksheet.Cells.Item($rowStartIdx, $colStartIdx), $Worksheet.Cells.Item($rowEndIdx, $colEndIdx)))
}

function Get-OverlayClipboardImage {
    for ($k = 0; $k -lt 12; $k++) {
        Start-Sleep -Milliseconds 120
        try {
            if ([System.Windows.Forms.Clipboard]::ContainsImage()) {
                $img = [System.Windows.Forms.Clipboard]::GetImage()
                if ($null -ne $img) { return $img }
            }
        } catch { }
    }
    return $null
}

function Copy-OverlayRangeBitmap {
    param($Worksheet, $Range)
    try { $Worksheet.Activate() | Out-Null } catch { }
    try { [System.Windows.Forms.Clipboard]::Clear() } catch { }
    $Range.CopyPicture(1, 2) | Out-Null
    $img = Get-OverlayClipboardImage
    if ($null -eq $img) {
        # 再試行（画面表示の見た目で取り直す）
        try { [System.Windows.Forms.Clipboard]::Clear() } catch { }
        try { $Range.CopyPicture(1, 2) | Out-Null } catch { }
        $img = Get-OverlayClipboardImage
    }
    return $img
}

function Convert-OverlayCropToPngBytes {
    param($Image, $Range, [double[]]$Union)
    $rl = [double]$Range.Left
    $rt = [double]$Range.Top
    $rw = [double]$Range.Width
    $rh = [double]$Range.Height
    if ($rw -le 0 -or $rh -le 0) { return $null }
    $sx = [double]$Image.Width / $rw
    $sy = [double]$Image.Height / $rh
    $x0 = [int][Math]::Floor(($Union[0] - $rl) * $sx)
    $y0 = [int][Math]::Floor(($Union[1] - $rt) * $sy)
    $x1 = [int][Math]::Ceiling(($Union[2] - $rl) * $sx)
    $y1 = [int][Math]::Ceiling(($Union[3] - $rt) * $sy)
    if ($x0 -lt 0) { $x0 = 0 }
    if ($y0 -lt 0) { $y0 = 0 }
    if ($x1 -gt $Image.Width) { $x1 = $Image.Width }
    if ($y1 -gt $Image.Height) { $y1 = $Image.Height }
    $cw = $x1 - $x0
    $ch = $y1 - $y0
    if ($cw -lt 2 -or $ch -lt 2) { return $null }
    $crop = New-Object System.Drawing.Bitmap($cw, $ch, [System.Drawing.Imaging.PixelFormat]::Format24bppRgb)
    try {
        $g = [System.Drawing.Graphics]::FromImage($crop)
        try {
            $g.Clear([System.Drawing.Color]::White)
            $g.DrawImage($Image, (New-Object System.Drawing.Rectangle(0, 0, $cw, $ch)), (New-Object System.Drawing.Rectangle($x0, $y0, $cw, $ch)), [System.Drawing.GraphicsUnit]::Pixel)
        } finally { $g.Dispose() }
        $ms = New-Object System.IO.MemoryStream
        try {
            $crop.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
            return $ms.ToArray()
        } finally { $ms.Dispose() }
    } finally { $crop.Dispose() }
}

function Invoke-ExcelImageOverlayCapture {
    param($Exporter, [string]$LogPath, $LogEncoding)
    if ($null -eq $Exporter) { return }
    $pending = [int]$Exporter.PendingOverlayCount
    if ($pending -le 0) { return }
    $forceCs = ($env:DOC_TOOLS_OVERLAY_FORCE_CSHARP -eq "1")
    $excelApp = $null
    $books = @{}
    $comCount = 0
    $excelStarted = $false
    $script:OverlayComError = $null
    if (-not $forceCs) {
        try {
            $overlayExcelPid = 0
            $excelApp = New-Object -ComObject Excel.Application -ErrorAction Stop
            try { $overlayExcelPid = [ExcelSheetPdfMerger]::GetProcessIdForHwnd([long]$excelApp.Hwnd) } catch { $overlayExcelPid = 0 }
            $excelStarted = $true
            $excelApp.Visible = $false
            $excelApp.DisplayAlerts = $false
            # ScreenUpdating を止めると CopyPicture が白紙になるため、止めない
            try { $excelApp.ScreenUpdating = $true } catch { }
        } catch {
            $excelApp = $null
        }
    }
    try {
        if ($null -ne $excelApp) {
            $n = [int]$Exporter.ItemCount
            for ($i = 0; $i -lt $n; $i++) {
                if (-not $Exporter.NeedsComCapture($i)) { continue }
                $wbObj = $null
                $clip = $null
                try {
                    $wbPath = [string]$Exporter.GetItemWorkbook($i)
                    if (-not $books.ContainsKey($wbPath)) {
                        $books[$wbPath] = $excelApp.Workbooks.Open($wbPath, 0, $true)
                    }
                    $wbObj = $books[$wbPath]
                    $ws = $wbObj.Worksheets.Item([string]$Exporter.GetItemSheet($i))
                    $union = [double[]]$Exporter.GetItemUnion($i)
                    $range = Get-OverlayCoverRange -Worksheet $ws -L $union[0] -T $union[1] -R $union[2] -B $union[3]
                    if ($range -is [System.Array]) { $range = $range[$range.Length - 1] }
                    $clip = Copy-OverlayRangeBitmap -Worksheet $ws -Range $range
                    if ($null -eq $clip) { continue }
                    $png = Convert-OverlayCropToPngBytes -Image $clip -Range $range -Union $union
                    if ($null -ne $png -and $Exporter.SetComImage($i, [byte[]]$png)) { $comCount++ }
                } catch {
                    $script:OverlayComError = $_.Exception.Message
                    # COM で再現できない画像は後で C# 合成へ回す
                } finally {
                    if ($null -ne $clip) { $clip.Dispose() }
                    foreach ($comObj in @($range, $ws)) {
                        if ($null -ne $comObj -and [System.Runtime.InteropServices.Marshal]::IsComObject($comObj)) {
                            try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($comObj) } catch { }
                        }
                    }
                    $range = $null
                    $ws = $null
                }
            }
        }
    } finally {
        foreach ($b in @($books.Values)) {
            try { $b.Close($false) } catch { }
            try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($b) } catch { }
        }
        if ($null -ne $excelApp) {
            try { $excelApp.CutCopyMode = $false } catch { }
            try { $excelApp.Quit() } catch { }
            try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($excelApp) } catch { }
            $excelApp = $null
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        if ($overlayExcelPid -gt 0) {
            $waitedOv = 0
            while ($waitedOv -lt 1000) {
                if ($null -eq (Get-Process -Id $overlayExcelPid -ErrorAction SilentlyContinue)) { break }
                Start-Sleep -Milliseconds 100
                $waitedOv += 100
            }
            if ($null -ne (Get-Process -Id $overlayExcelPid -ErrorAction SilentlyContinue)) {
                try { Stop-Process -Id $overlayExcelPid -Force -ErrorAction SilentlyContinue } catch {}
            }
        }
        try { [System.Windows.Forms.Clipboard]::Clear() } catch { }
    }
    $csCount = [int]$Exporter.FinishOverlaysWithCSharp()
    if ($LogPath -and $script:OverlayComError) {
        $enc2 = if ($LogEncoding) { $LogEncoding } else { New-Object System.Text.UTF8Encoding($false) }
        [System.IO.File]::AppendAllText($LogPath, "[WARN:画像PDF] COM 再現できなかったため C# 合成へ切り替えました: " + $script:OverlayComError + "`r`n", $enc2)
    }
    if ($LogPath) {
        $enc = if ($LogEncoding) { $LogEncoding } else { New-Object System.Text.UTF8Encoding($false) }
        $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
        [System.IO.File]::AppendAllText($LogPath, "[$ts] [画像PDF] 重なり図形の合成: COM完全再現 $comCount 件 / C#合成 $csCount 件" + $(if ($forceCs) { " (C#合成を強制)" } elseif (-not $excelStarted) { " (Excel COM なし)" } else { "" }) + "`r`n", $enc)
    }
}


$scriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$configPath = Join-Path $scriptDir "excel_to_csv_config.json"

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
        [bool]$IncludeSubFolder,
        [string]$TargetCount,
        [bool]$SkipHiddenSheet,
        [bool]$SkipHiddenRow,
        [bool]$IncludeXlsm,
        [bool]$ExportImagesToPdf,
        [string]$ImgPdfPaper,
        [string]$ImgPdfOrientation,
        [string]$ImgPdfCols,
        [string]$ImgPdfRows,
        [string]$ImgPdfJpegQuality,
        [string]$ImgPdfMaxWidthPx,
        [string]$ImgPdfMaxPages,
        [string]$ImgPdfMaxSizeMB,
        [string]$PdfMode = "Sheet",
        [bool]$SheetPdfOnlyVisual = $true,
        [bool]$SheetPdfFitWidth = $true,
        [bool]$SheetPdfIncludeHidden = $false,
        [string]$SheetPdfJpegQuality = "80",
        [string]$SheetPdfMaxImageWidthPx = "1600",
        [string]$SheetPdfMaxPages = "100",
        [string]$SheetPdfMaxSizeMB = "50"
    )
    $obj = [PSCustomObject]@{
        SrcDir           = $SrcDir
        OutDir           = $OutDir
        Prefix           = $Prefix
        IncludeSubFolder = $IncludeSubFolder
        TargetCount      = $TargetCount
        SkipHiddenSheet  = $SkipHiddenSheet
        SkipHiddenRow    = $SkipHiddenRow
        IncludeXlsm      = $IncludeXlsm
        ExportImagesToPdf = $ExportImagesToPdf
        ImgPdfPaper      = $ImgPdfPaper
        ImgPdfOrientation = $ImgPdfOrientation
        ImgPdfCols       = $ImgPdfCols
        ImgPdfRows       = $ImgPdfRows
        ImgPdfJpegQuality = $ImgPdfJpegQuality
        ImgPdfMaxWidthPx = $ImgPdfMaxWidthPx
        ImgPdfMaxPages           = $ImgPdfMaxPages
        ImgPdfMaxSizeMB          = $ImgPdfMaxSizeMB
        PdfMode                  = $PdfMode
        SheetPdfOnlyVisual       = $SheetPdfOnlyVisual
        SheetPdfFitWidth         = $SheetPdfFitWidth
        SheetPdfIncludeHidden    = $SheetPdfIncludeHidden
        SheetPdfJpegQuality      = $SheetPdfJpegQuality
        SheetPdfMaxImageWidthPx  = $SheetPdfMaxImageWidthPx
        SheetPdfMaxPages         = $SheetPdfMaxPages
        SheetPdfMaxSizeMB        = $SheetPdfMaxSizeMB
    }
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    $json = $obj | ConvertTo-Json -Depth 2
    [System.IO.File]::WriteAllText($configPath, $json, $utf8NoBom)
}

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

function Escape-CsvField {
    param([string]$Text)
    if ($null -eq $Text) { return "" }
    if ($Text.Contains(",") -or $Text.Contains('"') -or $Text.Contains("`r") -or $Text.Contains("`n")) {
        return '"' + $Text.Replace('"', '""') + '"'
    }
    return $Text
}

function Convert-ColIndexToLetter {
    param([int]$ColIndex)
    $colName = ""
    [int]$n = $ColIndex
    while ($n -gt 0) {
        [int]$rem = ($n - 1) % 26
        $colName = [char][int](65 + $rem) + $colName
        $n = [int][Math]::Floor([double]($n - 1) / 26)
    }
    return $colName
}

function Convert-ExcelColorToHex {
    param($ExcelColor)
    if ($null -eq $ExcelColor -or $ExcelColor -is [System.DBNull]) {
        return $null
    }
    try {
        $c = [int64]$ExcelColor
        if ($c -lt 0) { return $null }
        $r = $c -band 0xFF
        $g = ($c -shr 8) -band 0xFF
        $b = ($c -shr 16) -band 0xFF
        return ("#{0:X2}{1:X2}{2:X2}" -f $r, $g, $b)
    } catch {
        return $null
    }
}

function Format-ColorLabel {
    param([string]$Hex)
    if ([string]::IsNullOrEmpty($Hex)) { return "-" }
    switch ($Hex) {
        "#000000" { return "黒(#000000)" }
        "#FFFFFF" { return "白(#FFFFFF)" }
        "#FF0000" { return "赤(#FF0000)" }
        "#0000FF" { return "青(#0000FF)" }
        "#008000" { return "緑(#008000)" }
        "#FFFF00" { return "黄(#FFFF00)" }
        default   { return $Hex }
    }
}

function Get-AlignmentLabel {
    param(
        $AlignVal,
        [string]$Axis
    )
    if ($null -eq $AlignVal -or $AlignVal -is [System.DBNull]) { return "-" }
    try {
        $v = [int]$AlignVal
    } catch {
        return "-"
    }
    if ($Axis -eq "H") {
        switch ($v) {
            1      { return "標準" }
            -4131  { return "左詰め" }
            -4108  { return "中央揃え" }
            -4152  { return "右詰め" }
            -4130  { return "両端揃え" }
            -4117  { return "均等割り付け" }
            5      { return "繰り返し" }
            7      { return "選択範囲内で中央" }
            default { return [string]$v }
        }
    } else {
        switch ($v) {
            -4160  { return "上詰め" }
            -4108  { return "中央揃え" }
            -4107  { return "下詰め" }
            -4130  { return "両端揃え" }
            -4117  { return "均等割り付け" }
            default { return [string]$v }
        }
    }
}

function Escape-MarkdownCell {
    param([string]$Text)
    if ($null -eq $Text) { return "" }
    $t = $Text -replace "\r\n", "<br>" -replace "\r", "<br>" -replace "\n", "<br>"
    $t = $t -replace "\|", "\|"
    return $t.Trim()
}

function Format-ComValidationLabel {
    param($ValidationObj)
    if ($null -eq $ValidationObj) { return "-" }
    try {
        $vType = [int]$ValidationObj.Type
    } catch {
        return "-"
    }
    # xlValidateInputOnly = 0
    if ($vType -eq 0) { return "-" }
    $tLabel = switch ($vType) {
        1 { "整数" }
        2 { "小数点数" }
        3 { "リスト" }
        4 { "日付" }
        5 { "時刻" }
        6 { "文字列の長さ" }
        7 { "ユーザー設定" }
        default { "その他($vType)" }
    }
    $f1 = ""
    $f2 = ""
    try { $f1 = [string]$ValidationObj.Formula1 } catch { }
    try { $f2 = [string]$ValidationObj.Formula2 } catch { }

    if ($vType -eq 3) {
        if ([string]::IsNullOrEmpty($f1)) { return $tLabel }
        return "$tLabel`: $f1"
    }
    if ($vType -eq 7) {
        if ([string]::IsNullOrEmpty($f1)) { return $tLabel }
        $cf = if ($f1.StartsWith("=")) { $f1 } else { "=$f1" }
        return "$tLabel`: $cf"
    }
    $opLabel = "次の値の間"
    try {
        $op = [int]$ValidationObj.Operator
        $opLabel = switch ($op) {
            1 { "次の値の間" }
            2 { "次の値の間以外" }
            3 { "次の値に等しい" }
            4 { "次の値に等しくない" }
            5 { "次の値より大きい" }
            6 { "次の値より小さい" }
            7 { "次の値以上" }
            8 { "次の値以下" }
            default { "演算子($op)" }
        }
    } catch { }

    if (-not [string]::IsNullOrEmpty($f2)) {
        return "$tLabel ($opLabel): $f1 ～ $f2"
    } elseif (-not [string]::IsNullOrEmpty($f1)) {
        return "$tLabel ($opLabel): $f1"
    }
    return $tLabel
}

function Format-ComCfRuleRow {
    param(
        $FcObj,
        [int]$PriorityIndex
    )
    $fcType = 0
    try { $fcType = [int]$FcObj.Type } catch { }
    $typeLabel = switch ($fcType) {
        1  { "セルの強調(値比較)" }
        2  { "数式を使用" }
        3  { "カラースケール" }
        4  { "データバー" }
        5  { "上位/下位" }
        6  { "アイコンセット" }
        8  { "一意/重複する値" }
        9  { "指定文字列を含む" }
        10 { "空白" }
        11 { "日付" }
        12 { "空白以外" }
        13 { "エラー" }
        16 { "エラー以外" }
        default { "条件($fcType)" }
    }
    $appliesTo = ""
    try { $appliesTo = $FcObj.AppliesTo.Address($false, $false) } catch { }
    $prio = $PriorityIndex
    try { $prio = [int]$FcObj.Priority } catch { }

    $f1 = ""; $f2 = ""
    try { $f1 = [string]$FcObj.Formula1 } catch { }
    try { $f2 = [string]$FcObj.Formula2 } catch { }
    $condStr = $typeLabel
    if (-not [string]::IsNullOrEmpty($f1) -and -not [string]::IsNullOrEmpty($f2)) {
        $condStr += ": $f1 / $f2"
    } elseif (-not [string]::IsNullOrEmpty($f1)) {
        $condStr += ": $f1"
    }

    $fmtParts = New-Object System.Collections.Generic.List[string]
    try {
        $fcColor = Convert-ExcelColorToHex -ExcelColor $FcObj.Font.Color
        if ($fcColor) { $fmtParts.Add("文字色:" + (Format-ColorLabel -Hex $fcColor)) }
    } catch { }
    try {
        if ($FcObj.Interior.ColorIndex -ne -4142) {
            $bgColor = Convert-ExcelColorToHex -ExcelColor $FcObj.Interior.Color
            if ($bgColor) { $fmtParts.Add("背景色:" + (Format-ColorLabel -Hex $bgColor)) }
        }
    } catch { }
    try { if ($FcObj.Font.Bold -eq $true) { $fmtParts.Add("太字") } } catch { }
    try { if ($FcObj.Font.Italic -eq $true) { $fmtParts.Add("斜体") } } catch { }
    try { if ($FcObj.Font.Strikethrough -eq $true) { $fmtParts.Add("取消線:あり") } } catch { }
    try { if ($FcObj.StopIfTrue -eq $true) { $fmtParts.Add("条件を満たす場合は停止") } } catch { }

    $fmtStr = if ($fmtParts.Count -gt 0) { $fmtParts -join " / " } else { "-" }

    $fields = @(
        "条件付き書式",
        "優先順:$prio",
        (Escape-CsvField -Text $appliesTo),
        (Escape-CsvField -Text $condStr),
        (Escape-CsvField -Text $fmtStr)
    )
    return ($fields -join ",")
}

function Get-FormattedCellContentAndStyles {
    param(
        $Cell,
        [string]$RawText
    )
    $fontColorObj = $Cell.Font.Color
    $strikeObj    = $Cell.Font.Strikethrough

    $isMixedColor  = ($fontColorObj -is [System.DBNull])
    $isMixedStrike = ($strikeObj -is [System.DBNull])

    if (-not $isMixedColor -and -not $isMixedStrike) {
        $hex = Convert-ExcelColorToHex -ExcelColor $fontColorObj
        $strikeLabel = if ($strikeObj -eq $true) { "あり" } else { "なし" }
        $displayText = if ($strikeObj -eq $true) { "~~$RawText~~" } else { $RawText }
        return [PSCustomObject]@{
            DisplayText = $displayText
            FontColor   = Format-ColorLabel -Hex $hex
            Strike      = $strikeLabel
            ExtraNote   = ""
        }
    }

    # 部分書式（混在）の場合、文字単位で取り消し線・色を走査
    $len = $RawText.Length
    $sb = New-Object System.Text.StringBuilder
    $colorSet = New-Object System.Collections.Generic.List[string]
    $hasStrikeTrue = $false
    $hasStrikeFalse = $false

    $prevStrike = $null
    $runSb = New-Object System.Text.StringBuilder

    for ($idx = 1; $idx -le $len; $idx++) {
        $chObj = $Cell.Characters($idx, 1)
        $chChar = $RawText.Substring($idx - 1, 1)
        $chStrike = ($chObj.Font.Strikethrough -eq $true)
        $chColorHex = Convert-ExcelColorToHex -ExcelColor $chObj.Font.Color
        if ($chColorHex -and -not $colorSet.Contains($chColorHex)) {
            $colorSet.Add($chColorHex)
        }
        if ($chStrike) { $hasStrikeTrue = $true } else { $hasStrikeFalse = $true }

        if ($null -eq $prevStrike) {
            $prevStrike = $chStrike
            $runSb.Append($chChar) | Out-Null
        } elseif ($chStrike -eq $prevStrike) {
            $runSb.Append($chChar) | Out-Null
        } else {
            $seg = $runSb.ToString()
            if ($prevStrike) { $sb.Append("~~$seg~~") | Out-Null } else { $sb.Append($seg) | Out-Null }
            $runSb.Clear() | Out-Null
            $runSb.Append($chChar) | Out-Null
            $prevStrike = $chStrike
        }
    }
    if ($runSb.Length -gt 0) {
        $seg = $runSb.ToString()
        if ($prevStrike) { $sb.Append("~~$seg~~") | Out-Null } else { $sb.Append($seg) | Out-Null }
    }

    $strikeLabel = if ($hasStrikeTrue -and $hasStrikeFalse) {
        "一部あり"
    } elseif ($hasStrikeTrue) {
        "あり"
    } else {
        "なし"
    }

    $colorLabels = @()
    foreach ($hx in $colorSet) {
        $colorLabels += (Format-ColorLabel -Hex $hx)
    }
    $colorText = if ($colorLabels.Count -gt 0) { $colorLabels -join ", " } else { "-" }

    $notes = @()
    if ($isMixedStrike) { $notes += "一部取り消し線" }
    if ($isMixedColor)  { $notes += "一部文字色変更" }

    return [PSCustomObject]@{
        DisplayText = $sb.ToString()
        FontColor   = $colorText
        Strike      = $strikeLabel
        ExtraNote   = ($notes -join ", ")
    }
}

function Write-PartFile {
    param(
        [string]$OutDir,
        [string]$Prefix,
        [string[]]$SubFolders,
        [int]$PartNum,
        [System.Text.StringBuilder]$BodySb,
        [System.Collections.ArrayList]$PartEntries,
        [System.Text.Encoding]$Encoding
    )
    $baseName = "merged_excel_{0:D3}.txt" -f $PartNum
    $fileName = Build-OutputFileName -Prefix $Prefix -SubFolders $SubFolders -BaseFileName $baseName
    $outPath = Join-Path $OutDir $fileName
    $fullText = $BodySb.ToString()
    [System.IO.File]::WriteAllText($outPath, $fullText, $Encoding)

    $outInfo = Get-Item -LiteralPath $outPath
    $wordCount = ($fullText.Trim() -split '\s+').Count
    return [PSCustomObject]@{
        FileName = $fileName
        Bytes    = $outInfo.Length
        Chars    = $fullText.Length
        Words    = $wordCount
    }
}

function Convert-ColLetterToIndex {
    param([string]$ColLetters)
    [int]$sum = 0
    for ($i = 0; $i -lt $ColLetters.Length; $i++) {
        $sum = $sum * 26 + ([int][char]$ColLetters[$i] - 64)
    }
    return $sum
}

function Invoke-ParseXlsxFast {
    param(
        [System.IO.FileInfo]$File,
        [string]$RelPath,
        [string]$GroupKey,
        [string[]]$SubFolders,
        [bool]$SkipHiddenSheet,
        [bool]$SkipHiddenRow,
        [int]$FileIdx,
        [int]$TotalFiles,
        [System.Windows.Forms.Label]$StatusLabel,
        [System.Collections.ArrayList]$SheetItems,
        [ref]$TotalValidRows
    )

    $wbResult = [FastXlsxParser]::ParseWorkbook(
        $File.FullName,
        $RelPath,
        $SkipHiddenSheet,
        $SkipHiddenRow,
        $FileIdx,
        $TotalFiles,
        $File.Name,
        $StatusLabel
    )

    foreach ($res in $wbResult.Sheets) {
        $TotalValidRows.Value += $res.RowCount
        $SheetItems.Add([PSCustomObject]@{
            OutFile    = ""
            GroupKey   = $GroupKey
            SubFolders = $SubFolders
            RelPath    = $RelPath
            BookName   = $File.Name
            SheetName  = $res.SheetName
            RowCount   = $res.RowCount
            Chars      = $res.Chars
            Block      = $res.Block
        }) | Out-Null
    }
}

# ===== 図形・画像 (COM Shapes) の読み取り =====
$script:ComShapeHeader = "図形ID,名前,種類,オートシェイプ種別,重なり順,表示状態,親グループID,アンカー種別,開始セル,開始列ずれpt,開始行ずれpt,終了セル,終了列ずれpt,終了行ずれpt,左pt,上pt,幅pt,高さpt,回転角度,反転,吹き出し先端X_pt,吹き出し先端Y_pt,吹き出し先端セル,テキスト,取り消し線,文字色,フォント,フォントサイズ,太字,塗りつぶし色,枠線色,枠線種別,コネクタ始点接続,コネクタ終点接続,コネクタ矢印,画像参照先,代替テキスト"

function Format-ShapePt {
    param($Value)
    if ($null -eq $Value) { return "" }
    $r = [Math]::Round([double]$Value, 2, [MidpointRounding]::AwayFromZero)
    if ($r -eq 0) { $r = 0 }
    return $r.ToString("0.00", [System.Globalization.CultureInfo]::InvariantCulture)
}

function Get-ComShapeColorLabel {
    param($ColorValue)
    $hex = Convert-ExcelColorToHex -ExcelColor $ColorValue
    if ([string]::IsNullOrEmpty($hex)) { return "" }
    return (Format-ColorLabel -Hex $hex)
}

function Get-ComAutoShapePresetName {
    param([int]$AutoShapeType)
    switch ($AutoShapeType) {
        1 { return "rect" }
        2 { return "parallelogram" }
        3 { return "trapezoid" }
        4 { return "diamond" }
        5 { return "roundRect" }
        6 { return "octagon" }
        7 { return "triangle" }
        8 { return "rtTriangle" }
        9 { return "ellipse" }
        10 { return "hexagon" }
        11 { return "plus" }
        12 { return "pentagon" }
        13 { return "can" }
        16 { return "cube" }
        19 { return "arc" }
        21 { return "plaque" }
        105 { return "wedgeRectCallout" }
        106 { return "wedgeRoundRectCallout" }
        107 { return "wedgeEllipseCallout" }
        108 { return "cloudCallout" }
        109 { return "lineCallout1" }
        110 { return "lineCallout2" }
        111 { return "lineCallout3" }
        112 { return "lineCallout4" }
        113 { return "accentCallout1" }
        114 { return "accentCallout2" }
        115 { return "accentCallout3" }
        116 { return "accentCallout4" }
        117 { return "borderCallout1" }
        118 { return "borderCallout2" }
        119 { return "borderCallout3" }
        120 { return "borderCallout4" }
        121 { return "accentBorderCallout1" }
        122 { return "accentBorderCallout2" }
        123 { return "accentBorderCallout3" }
        124 { return "accentBorderCallout4" }
        default { return "autoShapeType($AutoShapeType)" }
    }
}

function Get-ComDashName {
    param([int]$DashStyle)
    switch ($DashStyle) {
        1 { return "solid" }
        2 { return "sysDash" }
        3 { return "sysDot" }
        4 { return "dash" }
        5 { return "dashDot" }
        6 { return "lgDash" }
        7 { return "lgDashDot" }
        8 { return "lgDashDotDot" }
        10 { return "sysDashDot" }
        default { return "dash($DashStyle)" }
    }
}

function Get-ComArrowName {
    param([int]$ArrowStyle)
    switch ($ArrowStyle) {
        2 { return "triangle" }
        3 { return "arrow" }
        4 { return "stealth" }
        5 { return "diamond" }
        6 { return "oval" }
        default { return "" }
    }
}

function Get-ComCellAtPoint {
    param($Worksheet, [double]$X, [double]$Y)
    try {
        $col = 1
        while ($col -lt 16384) {
            $c = $Worksheet.Cells.Item(1, $col)
            $cl = [double]$c.Left
            $cw = [double]$c.Width
            if ($X -lt $cl + $cw) { break }
            $col++
        }
        $row = 1
        while ($row -lt 1048576) {
            $r = $Worksheet.Cells.Item($row, 1)
            $rt = [double]$r.Top
            $rh = [double]$r.Height
            if ($Y -lt $rt + $rh) { break }
            $row++
        }
        return "$(Convert-ColIndexToLetter -ColIndex $col)$row"
    } catch {
        return ""
    }
}

function Get-ComShapeRows {
    param($Worksheet, $Shape, [string]$ParentId, [string]$ParentAnchor, [hashtable]$Counter, $Rows)

    $shapeType = -1
    try { $shapeType = [int]$Shape.Type } catch { }
    if ($shapeType -eq 4) { return } # msoComment は対象外

    $Counter.Z = [int]$Counter.Z + 1

    $id = ""; try { $id = [string]$Shape.ID } catch { }
    $name = ""; try { $name = [string]$Shape.Name } catch { }

    $autoType = 0
    try { $autoType = [int]$Shape.AutoShapeType } catch { }

    $kind = switch ($shapeType) {
        1 { "オートシェイプ" }
        2 { "オートシェイプ" }
        17 { "テキストボックス" }
        9 { "コネクタ" }
        13 { "画像" }
        11 { "画像" }
        6 { "グループ" }
        3 { "グラフ等" }
        default { "その他($shapeType)" }
    }

    $preset = ""
    if ($shapeType -eq 1 -or $shapeType -eq 2 -or $shapeType -eq 17) {
        if ($autoType -gt 0) { $preset = Get-ComAutoShapePresetName -AutoShapeType $autoType }
    } elseif ($shapeType -eq 9) {
        $preset = "straightConnector1"
        try {
            $ct = [int]$Shape.ConnectorFormat.Type
            if ($ct -eq 2) { $preset = "bentConnector3" } elseif ($ct -eq 3) { $preset = "curvedConnector3" }
        } catch { }
    } elseif ($shapeType -eq 13 -or $shapeType -eq 11) {
        $preset = "rect"
    }

    $visible = "表示"
    try { if ([int]$Shape.Visible -eq 0) { $visible = "非表示" } } catch { }

    $anchor = $ParentAnchor
    if ([string]::IsNullOrEmpty($ParentId)) {
        $anchor = ""
        try {
            switch ([int]$Shape.Placement) {
                1 { $anchor = "twoCellAnchor" }
                2 { $anchor = "oneCellAnchor" }
                3 { $anchor = "absoluteAnchor" }
            }
        } catch { }
    }

    $left = 0.0; $top = 0.0; $width = 0.0; $height = 0.0
    try { $left = [double]$Shape.Left } catch { }
    try { $top = [double]$Shape.Top } catch { }
    try { $width = [double]$Shape.Width } catch { }
    try { $height = [double]$Shape.Height } catch { }

    $startCell = ""; $startColOff = ""; $startRowOff = ""
    $endCell = ""; $endColOff = ""; $endRowOff = ""
    try {
        $tl = $Shape.TopLeftCell
        $startCell = [string]$tl.Address($false, $false)
        $startColOff = Format-ShapePt ($left - [double]$tl.Left)
        $startRowOff = Format-ShapePt ($top - [double]$tl.Top)
    } catch { }
    try {
        $br = $Shape.BottomRightCell
        $endCell = [string]$br.Address($false, $false)
        $endColOff = Format-ShapePt (($left + $width) - [double]$br.Left)
        $endRowOff = Format-ShapePt (($top + $height) - [double]$br.Top)
    } catch { }

    $rot = 0.0
    try { $rot = [double]$Shape.Rotation } catch { }
    $fh = $false; $fv = $false
    try { $fh = ([int]$Shape.HorizontalFlip -eq -1) } catch { }
    try { $fv = ([int]$Shape.VerticalFlip -eq -1) } catch { }
    $flip = if ($fh -and $fv) { "水平・垂直" } elseif ($fh) { "水平" } elseif ($fv) { "垂直" } else { "" }

    # テキスト
    $text = ""
    try {
        $text = [string]$Shape.TextFrame2.TextRange.Text
    } catch {
        try { $text = [string]$Shape.TextFrame.Characters().Text } catch { }
    }
    if ($null -eq $text) { $text = "" }
    $cr = [string][char]13; $lf = [string][char]10; $vt = [string][char]11
    $text = $text.Replace($cr + $lf, $lf).Replace($cr, $lf).Replace($vt, $lf)
    $text = $text.TrimEnd([char]10)

    $strike = "なし"
    if ($text.Length -gt 0) {
        try {
            $tr2 = $Shape.TextFrame2.TextRange
            $sv = [int]$tr2.Font.StrikeThrough
            if ($sv -eq -2) {
                $strike = "一部あり"
            } else {
                $runs = $tr2.Runs()
                $rCount = [int]$runs.Count
                if ($rCount -gt 1) {
                    $rHit = 0; $rTotal = 0
                    for ($ri = 1; $ri -le $rCount; $ri++) {
                        $run = $runs.Item($ri)
                        $rt = ""
                        try { $rt = [string]$run.Text } catch { }
                        if ([string]::IsNullOrWhiteSpace($rt)) { continue }
                        $rTotal++
                        try { if ([int]$run.Font.StrikeThrough -eq -1) { $rHit++ } } catch { }
                    }
                    if ($rTotal -gt 0 -and $rHit -eq $rTotal) { $strike = "あり" }
                    elseif ($rHit -gt 0) { $strike = "一部あり" }
                    else { $strike = "なし" }
                } else {
                    if ($sv -eq -1) { $strike = "あり" } else { $strike = "なし" }
                }
            }
        } catch {
            try {
                $n = [int]$Shape.TextFrame.Characters().Count
                $hit = 0; $total = 0
                for ($ci = 1; $ci -le $n; $ci++) {
                    $ch = [string]$Shape.TextFrame.Characters($ci, 1).Text
                    if ([string]::IsNullOrWhiteSpace($ch)) { continue }
                    $total++
                    try { if ($Shape.TextFrame.Characters($ci, 1).Font.Strikethrough -eq $true) { $hit++ } } catch { }
                }
                if ($total -gt 0 -and $hit -eq $total) { $strike = "あり" } elseif ($hit -gt 0) { $strike = "一部あり" }
            } catch { }
        }
    }

    $fontColor = ""; $fontName = ""; $fontSize = ""; $bold = ""
    if ($text.Length -gt 0) {
        try { $fontColor = Get-ComShapeColorLabel -ColorValue $Shape.TextFrame2.TextRange.Font.Fill.ForeColor.RGB } catch {
            try { $fontColor = Get-ComShapeColorLabel -ColorValue $Shape.TextFrame.Characters().Font.Color } catch { }
        }
        try { $fontName = [string]$Shape.TextFrame2.TextRange.Font.Name } catch {
            try { $fontName = [string]$Shape.TextFrame.Characters().Font.Name } catch { }
        }
        try {
            $fs = $null
            try { $fs = $Shape.TextFrame2.TextRange.Font.Size } catch { $fs = $Shape.TextFrame.Characters().Font.Size }
            if ($null -ne $fs) { $fontSize = ([double]$fs).ToString("0.##", [System.Globalization.CultureInfo]::InvariantCulture) }
        } catch { }
        $bold = "なし"
        try {
            $bv = $null
            try { $bv = $Shape.TextFrame2.TextRange.Font.Bold } catch { $bv = $Shape.TextFrame.Characters().Font.Bold }
            if ([int]$bv -eq -1) { $bold = "あり" }
        } catch { }
    }

    # 塗りつぶし・枠線
    $fill = ""
    if ($shapeType -ne 6) {
        try {
            if ([int]$Shape.Fill.Visible -eq 0) { $fill = "なし" }
            else { $fill = Get-ComShapeColorLabel -ColorValue $Shape.Fill.ForeColor.RGB }
        } catch { }
    }
    $lineColor = ""; $lineStyle = ""
    if ($shapeType -ne 6) {
        try {
            if ([int]$Shape.Line.Visible -eq 0) { $lineColor = "なし"; $lineStyle = "なし" }
            else {
                $lineColor = Get-ComShapeColorLabel -ColorValue $Shape.Line.ForeColor.RGB
                $lineStyle = "solid"
                try { $lineStyle = Get-ComDashName -DashStyle ([int]$Shape.Line.DashStyle) } catch { }
            }
        } catch { }
    }

    # コネクタ
    $connStart = ""; $connEnd = ""; $arrows = ""
    if ($shapeType -eq 9) {
        try { if ([int]$Shape.ConnectorFormat.BeginConnected -eq -1) { $connStart = [string]$Shape.ConnectorFormat.BeginConnectedShape.ID } } catch { }
        try { if ([int]$Shape.ConnectorFormat.EndConnected -eq -1) { $connEnd = [string]$Shape.ConnectorFormat.EndConnectedShape.ID } } catch { }
        $ap = New-Object System.Collections.Generic.List[string]
        try { $a = Get-ComArrowName -ArrowStyle ([int]$Shape.Line.BeginArrowheadStyle); if ($a) { $ap.Add("始点:$a") | Out-Null } } catch { }
        try { $a = Get-ComArrowName -ArrowStyle ([int]$Shape.Line.EndArrowheadStyle); if ($a) { $ap.Add("終点:$a") | Out-Null } } catch { }
        $arrows = $ap -join " / "
    }

    $alt = ""
    try { $alt = [string]$Shape.AlternativeText } catch { }

    # 吹き出し先端
    $tipX = ""; $tipY = ""; $tipCell = ""
    $isWedge = @(105, 106, 107, 108) -contains $autoType
    $isLineCallout = ($autoType -ge 109 -and $autoType -le 124)
    if (($shapeType -eq 1 -or $shapeType -eq 2) -and ($isWedge -or $isLineCallout)) {
        try {
            $adj = $Shape.Adjustments
            $getAdj = {
                param($idx, $def)
                try { return [double]$adj.Item($idx) } catch { return [double]$def }
            }
            if ($isWedge) {
                $a1 = & $getAdj 1 (-0.20833)
                $a2 = & $getAdj 2 0.625
                $tx = $left + $width / 2 + $width * $a1
                $ty = $top + $height / 2 + $height * $a2
            } else {
                $k = (($autoType - 109) % 4) + 1
                switch ($k) {
                    1 { $iy = 3; $ix = 4; $dy = 0.1875; $dx = -0.08333 }
                    2 { $iy = 5; $ix = 6; $dy = 0.1875; $dx = -0.16667 }
                    3 { $iy = 7; $ix = 8; $dy = 0.1875; $dx = -0.16667 }
                    default { $iy = 9; $ix = 10; $dy = 0.1875; $dx = -0.16667 }
                }
                $ax = & $getAdj $ix $dx
                $ay = & $getAdj $iy $dy
                $tx = $left + $width * $ax
                $ty = $top + $height * $ay
            }
            $cx = $left + $width / 2
            $cy = $top + $height / 2
            if ($fh) { $tx = 2 * $cx - $tx }
            if ($fv) { $ty = 2 * $cy - $ty }
            if ($rot -ne 0) {
                $rad = $rot * [Math]::PI / 180.0
                $ddx = $tx - $cx; $ddy = $ty - $cy
                $nx = $cx + $ddx * [Math]::Cos($rad) - $ddy * [Math]::Sin($rad)
                $ny = $cy + $ddx * [Math]::Sin($rad) + $ddy * [Math]::Cos($rad)
                $tx = $nx; $ty = $ny
            }
            $tipX = Format-ShapePt $tx
            $tipY = Format-ShapePt $ty
            $tipCell = Get-ComCellAtPoint -Worksheet $Worksheet -X $tx -Y $ty
        } catch { }
    }

    $rotText = if ($rot -eq 0) { "0" } else { Format-ShapePt $rot }
    $fields = @(
        (Escape-CsvField -Text $id),
        (Escape-CsvField -Text $name),
        (Escape-CsvField -Text $kind),
        (Escape-CsvField -Text $preset),
        [string]$Counter.Z,
        $visible,
        (Escape-CsvField -Text $ParentId),
        $anchor,
        $startCell,
        $startColOff,
        $startRowOff,
        $endCell,
        $endColOff,
        $endRowOff,
        (Format-ShapePt $left),
        (Format-ShapePt $top),
        (Format-ShapePt $width),
        (Format-ShapePt $height),
        $rotText,
        $flip,
        $tipX,
        $tipY,
        $tipCell,
        (Escape-CsvField -Text $text),
        $strike,
        (Escape-CsvField -Text $fontColor),
        (Escape-CsvField -Text $fontName),
        $fontSize,
        $bold,
        (Escape-CsvField -Text $fill),
        (Escape-CsvField -Text $lineColor),
        (Escape-CsvField -Text $lineStyle),
        $connStart,
        $connEnd,
        (Escape-CsvField -Text $arrows),
        "",
        (Escape-CsvField -Text $alt)
    )
    $Rows.Add(($fields -join ",")) | Out-Null

    if ($shapeType -eq 6) {
        try {
            $items = $Shape.GroupItems
            $cnt = [int]$items.Count
            for ($gi = 1; $gi -le $cnt; $gi++) {
                $child = $items.Item($gi)
                Get-ComShapeRows -Worksheet $Worksheet -Shape $child -ParentId $id -ParentAnchor $anchor -Counter $Counter -Rows $Rows
            }
        } catch { }
    }
}


# ===== グラフ (COM ChartObjects) の読み取り =====
$script:ComChartHeader = "グラフID,グラフ名,種類,タイトル,凡例位置,X軸タイトル,Y軸タイトル,アンカー種別,開始セル,終了セル,左pt,上pt,幅pt,高さpt,系列番号,系列名,系列名参照,カテゴリ参照,値参照,カテゴリ値一覧,データ値一覧,データソース補足"

function Get-ComChartTypeName {
    param([int]$ChartType)
    switch ($ChartType) {
        { $_ -in 51, 52, 53 } { return "縦棒グラフ" }
        { $_ -in 54, 55, 56, -4100 } { return "縦棒グラフ（3D）" }
        { $_ -in 57, 58, 59 } { return "横棒グラフ" }
        { $_ -in 60, 61, 62 } { return "横棒グラフ（3D）" }
        { $_ -in 4, 63, 64, 65, 66, 67 } { return "折れ線グラフ" }
        -4101 { return "折れ線グラフ（3D）" }
        { $_ -in 5, 68, 69, 71 } { return "円グラフ" }
        { $_ -in -4102, 70 } { return "円グラフ（3D）" }
        { $_ -in -4169, 72, 73, 74, 75 } { return "散布図" }
        { $_ -in 1, 76, 77 } { return "面グラフ" }
        { $_ -in -4098, 78, 79 } { return "面グラフ（3D）" }
        { $_ -in -4120, 80 } { return "ドーナツグラフ" }
        { $_ -in -4151, 81, 82 } { return "レーダーチャート" }
        { $_ -in 15, 87 } { return "バブルチャート" }
        default { return "グラフ($ChartType)" }
    }
}

function Get-ComChartLegendName {
    param([int]$Pos)
    switch ($Pos) {
        -4107 { return "下" }
        -4160 { return "上" }
        -4131 { return "左" }
        -4152 { return "右" }
        2 { return "右上" }
        default { return [string]$Pos }
    }
}

function Split-ComSeriesFormula {
    # =SERIES(名前, 分類, 値, 順序) を最上位のカンマで分ける
    param([string]$Formula)
    $result = @{ Name = ""; Cat = ""; Val = "" }
    if ([string]::IsNullOrEmpty($Formula)) { return $result }
    $s = $Formula.Trim()
    $open = $s.IndexOf("(")
    $close = $s.LastIndexOf(")")
    if ($open -lt 0 -or $close -le $open) { return $result }
    $inner = $s.Substring($open + 1, $close - $open - 1)
    $parts = New-Object System.Collections.Generic.List[string]
    $cur = New-Object System.Text.StringBuilder
    $depth = 0
    $inQuote = $false
    for ($i = 0; $i -lt $inner.Length; $i++) {
        $ch = $inner[$i]
        if ($ch -eq '"') {
            $inQuote = -not $inQuote
            [void]$cur.Append($ch)
        } elseif (-not $inQuote -and ($ch -eq '(' -or $ch -eq '{')) {
            $depth++
            [void]$cur.Append($ch)
        } elseif (-not $inQuote -and ($ch -eq ')' -or $ch -eq '}')) {
            $depth--
            [void]$cur.Append($ch)
        } elseif (-not $inQuote -and $depth -eq 0 -and $ch -eq ',') {
            $parts.Add($cur.ToString()) | Out-Null
            [void]$cur.Clear()
        } else {
            [void]$cur.Append($ch)
        }
    }
    $parts.Add($cur.ToString()) | Out-Null
    if ($parts.Count -ge 1) { $result.Name = $parts[0].Trim() }
    if ($parts.Count -ge 2) { $result.Cat = $parts[1].Trim() }
    if ($parts.Count -ge 3) { $result.Val = $parts[2].Trim() }
    return $result
}

function Join-ComChartValues {
    param($Values)
    if ($null -eq $Values) { return "" }
    $list = New-Object System.Collections.Generic.List[string]
    if ($Values -is [System.Array]) {
        foreach ($v in $Values) {
            if ($null -eq $v) { $list.Add("") | Out-Null } else { $list.Add([string]$v) | Out-Null }
        }
    } else {
        $list.Add([string]$Values) | Out-Null
    }
    return ($list -join "; ")
}

function Get-ComSheetChartSection {
    param($Worksheet)
    $rows = New-Object System.Collections.Generic.List[string]
    try {
        $chartObjects = $Worksheet.ChartObjects()
        $count = [int]$chartObjects.Count
    } catch {
        return ""
    }
    for ($ci = 1; $ci -le $count; $ci++) {
        $co = $null
        try { $co = $chartObjects.Item($ci) } catch { continue }
        if ($null -eq $co) { continue }
        $chart = $null
        try { $chart = $co.Chart } catch { }

        $name = ""
        try { $name = [string]$co.Name } catch { }

        $kind = ""
        try { if ($null -ne $chart) { $kind = Get-ComChartTypeName -ChartType ([int]$chart.ChartType) } } catch { }

        $title = ""
        try {
            if ($null -ne $chart -and $chart.HasTitle) { $title = [string]$chart.ChartTitle.Text }
        } catch { }

        $legend = ""
        try {
            if ($null -ne $chart -and $chart.HasLegend) { $legend = Get-ComChartLegendName -Pos ([int]$chart.Legend.Position) }
        } catch { }

        $xt = ""; $yt = ""
        try {
            $ax = $chart.Axes(1)
            if ($ax.HasTitle) { $xt = [string]$ax.AxisTitle.Text }
        } catch { }
        try {
            $ay = $chart.Axes(2)
            if ($ay.HasTitle) { $yt = [string]$ay.AxisTitle.Text }
        } catch { }

        $anchor = ""
        try {
            switch ([int]$co.Placement) {
                1 { $anchor = "twoCellAnchor" }
                2 { $anchor = "oneCellAnchor" }
                3 { $anchor = "absoluteAnchor" }
            }
        } catch { }

        $startCell = ""; $endCell = ""
        try { $startCell = [string]$co.TopLeftCell.Address($false, $false) } catch { }
        try { $endCell = [string]$co.BottomRightCell.Address($false, $false) } catch { }

        $left = ""; $top = ""; $width = ""; $height = ""
        try { $left = Format-ShapePt ([double]$co.Left) } catch { }
        try { $top = Format-ShapePt ([double]$co.Top) } catch { }
        try { $width = Format-ShapePt ([double]$co.Width) } catch { }
        try { $height = Format-ShapePt ([double]$co.Height) } catch { }

        $head = @(
            [string]$ci,
            (Escape-CsvField -Text $name),
            (Escape-CsvField -Text $kind),
            (Escape-CsvField -Text $title),
            (Escape-CsvField -Text $legend),
            (Escape-CsvField -Text $xt),
            (Escape-CsvField -Text $yt),
            $anchor,
            $startCell,
            $endCell,
            $left, $top, $width, $height
        )

        $seriesCount = 0
        $seriesColl = $null
        try {
            $seriesColl = $chart.SeriesCollection()
            $seriesCount = [int]$seriesColl.Count
        } catch { $seriesCount = 0 }

        if ($seriesCount -le 0) {
            $rows.Add((($head + @("", "", "", "", "", "", "", "")) -join ",")) | Out-Null
            continue
        }

        $isXY = ($kind -eq "散布図" -or $kind -eq "バブルチャート")
        for ($si = 1; $si -le $seriesCount; $si++) {
            $ser = $null
            try { $ser = $seriesColl.Item($si) } catch { }
            $serName = ""; $formula = ""; $xv = ""; $yv = ""
            if ($null -ne $ser) {
                try { $serName = [string]$ser.Name } catch { }
                try { $formula = [string]$ser.Formula } catch { }
                try { $xv = Join-ComChartValues -Values $ser.XValues } catch { }
                try { $yv = Join-ComChartValues -Values $ser.Values } catch { }
            }
            $parsed = Split-ComSeriesFormula -Formula $formula
            $nameRef = [string]$parsed.Name
            if ($nameRef.StartsWith('"') -and $nameRef.EndsWith('"') -and $nameRef.Length -ge 2) {
                # 系列名が文字列リテラルのときは参照ではない
                $nameRef = ""
                if ([string]::IsNullOrEmpty($serName)) { $serName = ([string]$parsed.Name).Trim('"') }
            }
            $catRef = [string]$parsed.Cat
            $valRef = [string]$parsed.Val
            $catVals = $xv
            $valVals = $yv
            if (-not $isXY) {
                # 通常のグラフでは XValues が分類、Values が値
                $catVals = $xv
                $valVals = $yv
            }
            $note = ""
            if ($isXY) {
                if ($kind -eq "バブルチャート") { $note = "バブルチャート: カテゴリ参照=X値参照, 値参照=Y値参照" }
                else { $note = "散布図: カテゴリ参照=X値参照, 値参照=Y値参照" }
            }
            $noCache = ((-not [string]::IsNullOrEmpty($catRef)) -and [string]::IsNullOrEmpty($catVals)) -or ((-not [string]::IsNullOrEmpty($valRef)) -and [string]::IsNullOrEmpty($valVals))
            if ($noCache) {
                if ($note.Length -gt 0) { $note = $note + " / キャッシュ値なし" } else { $note = "キャッシュ値なし" }
            }
            $tail = @(
                [string]$si,
                (Escape-CsvField -Text $serName),
                (Escape-CsvField -Text $nameRef),
                (Escape-CsvField -Text $catRef),
                (Escape-CsvField -Text $valRef),
                (Escape-CsvField -Text $catVals),
                (Escape-CsvField -Text $valVals),
                (Escape-CsvField -Text $note)
            )
            $rows.Add((($head + $tail) -join ",")) | Out-Null
        }
    }
    if ($rows.Count -eq 0) { return "" }
    $sb = New-Object System.Text.StringBuilder
    $sb.AppendLine("[グラフ]") | Out-Null
    $sb.AppendLine($script:ComChartHeader) | Out-Null
    foreach ($r in $rows) { $sb.AppendLine($r) | Out-Null }
    $sb.AppendLine("") | Out-Null
    return $sb.ToString()
}

function Get-ComSheetShapeSection {
    param($Worksheet)
    $rows = New-Object System.Collections.Generic.List[string]
    try {
        $shapes = $Worksheet.Shapes
        $count = [int]$shapes.Count
        $counter = @{ Z = 0 }
        for ($si = 1; $si -le $count; $si++) {
            $shp = $shapes.Item($si)
            Get-ComShapeRows -Worksheet $Worksheet -Shape $shp -ParentId "" -ParentAnchor "" -Counter $counter -Rows $rows
        }
    } catch { }
    if ($rows.Count -eq 0) { return "" }
    $sb = New-Object System.Text.StringBuilder
    $sb.AppendLine("[図形・画像]") | Out-Null
    $sb.AppendLine($script:ComShapeHeader) | Out-Null
    foreach ($r in $rows) { $sb.AppendLine($r) | Out-Null }
    $sb.AppendLine("") | Out-Null
    return $sb.ToString()
}


function Split-V10CsvLine {
    param([string]$Line)
    $fields = New-Object System.Collections.Generic.List[string]
    $sb = New-Object System.Text.StringBuilder
    $inQuotes = $false
    $i = 0
    while ($i -lt $Line.Length) {
        $ch = $Line[$i]
        if ($inQuotes) {
            if ($ch -eq '"') {
                if (($i + 1) -lt $Line.Length -and $Line[$i + 1] -eq '"') {
                    [void]$sb.Append('"')
                    $i++
                } else {
                    $inQuotes = $false
                }
            } else {
                [void]$sb.Append($ch)
            }
        } else {
            if ($ch -eq '"') {
                $inQuotes = $true
            } elseif ($ch -eq ',') {
                $fields.Add($sb.ToString()) | Out-Null
                [void]$sb.Clear()
            } else {
                [void]$sb.Append($ch)
            }
        }
        $i++
    }
    $fields.Add($sb.ToString()) | Out-Null
    return ,$fields.ToArray()
}

function Join-V10CsvFields {
    param([string[]]$Fields)
    $out = New-Object System.Collections.Generic.List[string]
    foreach ($f in $Fields) {
        $v = if ($null -eq $f) { "" } else { [string]$f }
        if ($v.IndexOf(',') -ge 0 -or $v.IndexOf('"') -ge 0 -or $v.IndexOf([char]13) -ge 0 -or $v.IndexOf([char]10) -ge 0) {
            $out.Add('"' + $v.Replace('"', '""') + '"') | Out-Null
        } else {
            $out.Add($v) | Out-Null
        }
    }
    return ($out -join ',')
}

# Excel COM で読んだシート本文から、軽量のセル一覧だけを取り出す（.xls や高速読込できなかったブック用）
function Get-V10LightAddressesFromBlock {
    param([string]$Block)
    $addrs = New-Object System.Collections.Generic.List[string]
    $lines = $Block -split "`r`n"
    $inDetail = $false
    $seenHeader = $false
    $buf = ""
    for ($i = 1; $i -lt $lines.Count; $i++) {
        $line = $lines[$i]
        if (-not $inDetail) {
            if ($line -eq "[セル詳細]") { $inDetail = $true }
            continue
        }
        if ($buf.Length -eq 0 -and ($line -eq "" -or $line.StartsWith("["))) { break }
        if ($buf.Length -gt 0) { $buf += "`n" + $line } else { $buf = $line }
        $q = 0
        foreach ($ch in $buf.ToCharArray()) { if ($ch -eq '"') { $q++ } }
        if (($q % 2) -ne 0) { continue }
        $rec = $buf
        $buf = ""
        if (-not $seenHeader) { $seenHeader = $true; continue }
        $fields = Split-V10CsvLine -Line $rec
        if ($fields.Count -lt 13) { continue }
        $disp = $fields[3]
        $formula = $fields[4]
        if ([string]::IsNullOrWhiteSpace($disp) -and [string]::IsNullOrEmpty($formula)) { continue }
        [void]$addrs.Add([string]$fields[0])
    }
    return ,$addrs.ToArray()
}

function Convert-V10ComFontHex {
    param($ColorObj, $IndexObj, $ThemeObj)
    if ($null -eq $ColorObj -or $ColorObj -is [System.DBNull]) { return $null }
    $hex = Convert-ExcelColorToHex -ExcelColor $ColorObj
    if ([string]::IsNullOrEmpty($hex)) { return $null }
    $isAuto = $false
    try {
        if ($null -ne $IndexObj -and -not ($IndexObj -is [System.DBNull]) -and ([int]$IndexObj -eq -4105)) { $isAuto = $true }
    } catch { }
    $isBlack = $false
    try { if ([int64]$ColorObj -eq 0) { $isBlack = $true } } catch { }
    if ($isAuto -and $isBlack) { return $null }
    # 既定の文字色は ColorIndex=1 かつ ThemeColor あり（黒）。明示の黒は ThemeColor が空。
    if ($isBlack -and $null -ne $ThemeObj -and -not ($ThemeObj -is [System.DBNull]) -and [string]$ThemeObj -ne "") {
        try { if ([int]$ThemeObj -gt 0) { return $null } } catch { }
    }
    return $hex
}

function Get-V10ComCellLightStyle {
    param($Cell)
    $fore = ""
    $back = ""
    $bold = ""
    try {
        $colorObj = $Cell.Font.Color
        if ($colorObj -is [System.DBNull]) {
            $text = [string]$Cell.Text
            $set = New-Object System.Collections.Generic.List[string]
            for ($idx = 1; $idx -le $text.Length; $idx++) {
                $ch = $Cell.Characters($idx, 1)
                $hx = Convert-V10ComFontHex -ColorObj $ch.Font.Color -IndexObj $ch.Font.ColorIndex -ThemeObj $ch.Font.ThemeColor
                if ($hx -and -not $set.Contains($hx)) { [void]$set.Add($hx) }
            }
            if ($set.Count -gt 0) { $fore = ($set -join ", ") }
        } else {
            $hx = Convert-V10ComFontHex -ColorObj $colorObj -IndexObj $Cell.Font.ColorIndex -ThemeObj $Cell.Font.ThemeColor
            if ($hx) { $fore = $hx }
        }
    } catch { }
    try {
        if ($Cell.Interior.ColorIndex -ne -4142) {
            $bh = Convert-ExcelColorToHex -ExcelColor $Cell.Interior.Color
            if ($bh) { $back = $bh }
        }
    } catch { }
    try {
        $b = $Cell.Font.Bold
        if ($b -eq $true) {
            $bold = "あり"
        } elseif ($b -is [System.DBNull]) {
            $text = [string]$Cell.Text
            $any = $false
            $all = $true
            if ($text.Length -eq 0) { $all = $false }
            for ($idx = 1; $idx -le $text.Length; $idx++) {
                $cb = $Cell.Characters($idx, 1).Font.Bold
                if ($cb -eq $true) { $any = $true } else { $all = $false }
            }
            if ($any -and $all) { $bold = "あり" }
            elseif ($any) { $bold = "一部あり" }
        }
    } catch { }
    return [PSCustomObject]@{ Fore = $fore; Back = $back; Bold = $bold }
}

function Get-V10ComLightStyleMap {
    param(
        $Workbook,
        [string]$SheetName,
        [string[]]$Addresses
    )
    $map = @{}
    $ws = $null
    foreach ($cand in @($Workbook.Worksheets)) {
        if ([string]$cand.Name -eq $SheetName) { $ws = $cand; break }
    }
    if ($null -eq $ws) { return $map }
    foreach ($addr in $Addresses) {
        if ([string]::IsNullOrEmpty($addr)) { continue }
        try {
            $cell = $ws.Range($addr)
            $map[$addr] = Get-V10ComCellLightStyle -Cell $cell
        } catch { }
    }
    return $map
}

function Convert-V10LightColorLabel {
    param([string]$Label)
    if ([string]::IsNullOrWhiteSpace($Label) -or $Label -eq "-" -or $Label -eq "なし") { return "" }
    $found = New-Object System.Collections.Generic.List[string]
    foreach ($m in [regex]::Matches($Label, '#[0-9A-Fa-f]{6}')) {
        $hx = $m.Value.ToUpperInvariant()
        if (-not $found.Contains($hx)) { [void]$found.Add($hx) }
    }
    if ($found.Count -eq 0) { return "" }
    return ($found -join ", ")
}

function Convert-V10BlockToLightweight {
    param(
        [string]$Block,
        $StyleMap = $null
    )
    $lines = $Block -split "`r`n"
    $header = if ($lines.Count -gt 0) { $lines[0] } else { "" }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append($header)
    [void]$sb.Append("`r`n")
    [void]$sb.Append("[セル一覧（軽量）]`r`n")
    [void]$sb.Append("アドレス,表示値,数式,取り消し線,文字色,背景色,太字`r`n")
    $inDetail = $false
    $seenHeader = $false
    $records = New-Object System.Collections.Generic.List[string]
    $buf = ""
    for ($i = 1; $i -lt $lines.Count; $i++) {
        $line = $lines[$i]
        if (-not $inDetail) {
            if ($line -eq "[セル詳細]") { $inDetail = $true }
            continue
        }
        if ($buf.Length -eq 0 -and ($line -eq "" -or $line.StartsWith("["))) { break }
        if ($buf.Length -gt 0) { $buf += "`n" + $line } else { $buf = $line }
        $q = 0
        foreach ($ch in $buf.ToCharArray()) { if ($ch -eq '"') { $q++ } }
        if (($q % 2) -ne 0) { continue }
        $rec = $buf
        $buf = ""
        if (-not $seenHeader) { $seenHeader = $true; continue }
        $fields = Split-V10CsvLine -Line $rec
        if ($fields.Count -lt 13) { continue }
        $addr = $fields[0]
        $disp = $fields[3]
        $formula = $fields[4]
        $strike = $fields[12]
        if ([string]::IsNullOrWhiteSpace($disp) -and [string]::IsNullOrEmpty($formula)) { continue }
        if ($strike -eq "なし" -or $strike -eq "-") { $strike = "" }
        $fore = ""
        $back = ""
        $bold = ""
        if ($null -ne $StyleMap -and $StyleMap.ContainsKey($addr)) {
            $st = $StyleMap[$addr]
            $fore = [string]$st.Fore
            $back = [string]$st.Back
            $bold = [string]$st.Bold
        } else {
            if ($fields.Count -gt 6) { $fore = Convert-V10LightColorLabel -Label ([string]$fields[6]) }
            if ($fields.Count -gt 7) { $back = Convert-V10LightColorLabel -Label ([string]$fields[7]) }
            if ($fields.Count -gt 10) {
                $b = [string]$fields[10]
                if ($b -eq "太字") { $bold = "あり" }
                elseif ($b -eq "一部あり") { $bold = "一部あり" }
            }
        }
        $records.Add((Join-V10CsvFields -Fields @($addr, $disp, $formula, $strike, $fore, $back, $bold))) | Out-Null
    }
    foreach ($r in $records) {
        [void]$sb.Append($r)
        [void]$sb.Append("`r`n")
    }
    [void]$sb.Append("`r`n")
    return $sb.ToString()
}

function Convert-V10SheetItemsToLightweight {
    param(
        [string]$SrcDir,
        [System.Collections.ArrayList]$SheetItems,
        [bool]$SkipHiddenSheet,
        [bool]$SkipHiddenRow,
        [string]$LogOutPath,
        [System.Text.Encoding]$LogEncoding
    )
    $cache = @{}
    $script:V10LightComApp = $null
    $script:V10LightComBooks = $null
    foreach ($item in $SheetItems) {
        $wbPath = Join-Path $SrcDir ($item.RelPath -replace '/', '\')
        $extLower = [System.IO.Path]::GetExtension($wbPath).ToLower()
        $newBlock = $null
        if ($extLower -eq ".xlsx" -or $extLower -eq ".xlsm") {
            try {
                if (-not $cache.ContainsKey($wbPath)) {
                    $cache[$wbPath] = [V10LightEngine]::ReadBook($wbPath, (-not $SkipHiddenSheet), $SkipHiddenRow)
                }
                $book = $cache[$wbPath]
                $match = $null
                foreach ($sh in $book.Sheets) {
                    if ($sh.Name -eq [string]$item.SheetName) { $match = $sh; break }
                }
                if ($null -ne $match) {
                    $newBlock = [V10LightEngine]::BuildSheetBlock([string]$item.RelPath, $match)
                }
            } catch {
                $newBlock = $null
                $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                [System.IO.File]::AppendAllText($LogOutPath, "[$ts] [WARN:軽量出力] " + $item.RelPath + " / " + $item.SheetName + " : " + $_.Exception.Message + "`r`n", $LogEncoding)
            }
        }
        if ($null -eq $newBlock) {
            $styleMap = $null
            try {
                if ($null -eq $script:V10LightComApp) {
                    $script:V10LightComApp = New-Object -ComObject Excel.Application
                    $script:V10LightComApp.Visible = $false
                    $script:V10LightComApp.DisplayAlerts = $false
                    try { $script:V10LightComApp.AutomationSecurity = 3 } catch { }
                    $script:V10LightComBooks = @{}
                }
                if (-not $script:V10LightComBooks.ContainsKey($wbPath)) {
                    $script:V10LightComBooks[$wbPath] = $script:V10LightComApp.Workbooks.Open($wbPath, 0, $true)
                }
                $wbCom = $script:V10LightComBooks[$wbPath]
                $addrs = Get-V10LightAddressesFromBlock -Block ([string]$item.Block)
                $styleMap = Get-V10ComLightStyleMap -Workbook $wbCom -SheetName ([string]$item.SheetName) -Addresses $addrs
            } catch {
                $styleMap = $null
                $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                [System.IO.File]::AppendAllText($LogOutPath, "[$ts] [WARN:軽量出力] " + $item.RelPath + " / " + $item.SheetName + " : " + $_.Exception.Message + "`r`n", $LogEncoding)
            }
            $newBlock = Convert-V10BlockToLightweight -Block ([string]$item.Block) -StyleMap $styleMap
        }
        $item.Block = $newBlock
        $item.Chars = $newBlock.Length
    }
    if ($null -ne $script:V10LightComBooks) {
        foreach ($bk in @($script:V10LightComBooks.Values)) {
            try { $bk.Close($false) } catch { }
            try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($bk) } catch { }
        }
        $script:V10LightComBooks = $null
    }
    if ($null -ne $script:V10LightComApp) {
        try { $script:V10LightComApp.Quit() } catch { }
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($script:V10LightComApp) } catch { }
        $script:V10LightComApp = $null
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}

function Invoke-ExcelToCsv {
    param(
        [string]$SrcDir,
        [string]$OutDir,
        [string]$Prefix,
        [bool]$IncludeSubFolder,
        [int]$TargetCount,
        [bool]$SkipHiddenSheet,
        [bool]$SkipHiddenRow,
        [bool]$IncludeXlsm,
        [System.Windows.Forms.Label]$StatusLabel,
        [bool]$ExportImagesToPdf = $false,
        $ImgPdfOptions = $null,
        [string]$PdfMode = "Sheet",
        $SheetPdfOptions = $null,
        [bool]$Lightweight = $false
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

    $targetExts = @{ ".xls" = $true; ".xlsx" = $true }
    if ($IncludeXlsm) { $targetExts[".xlsm"] = $true }

    $files = @(Get-ChildItem -LiteralPath $SrcDir -Recurse -File |
        Where-Object {
            $targetExts.ContainsKey($_.Extension.ToLower()) -and
            (-not $_.Name.StartsWith("~$"))
        } |
        Sort-Object FullName)

    if ($files.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("対象の .xls / .xlsx / .xlsm ファイルが見つかりませんでした。", "情報") | Out-Null
        return
    }

    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)

    $logFileName = Build-OutputFileName -Prefix $Prefix -SubFolders $null -BaseFileName "excel_process_log.txt"
    $logOutPath = Join-Path $OutDir $logFileName
    $script:LastLogPath = $logOutPath
    $script:LastErrorFile = ""
    [int]$comOkCount = 0
    $startStamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    [System.IO.File]::WriteAllText($logOutPath, "=== Excel設計書 CSV化ツール 処理ログ ($startStamp) ===`r`n対象フォルダ: $SrcDir`r`n対象ファイル数: $($files.Count) 件`r`n`r`n", $utf8NoBom)
    $txtEncoding = if ($Lightweight) { New-Object System.Text.UTF8Encoding($true) } else { $utf8NoBom }
    [int]$fastOkCount = 0
    [int]$fallbackCount = 0
    [int]$comErrCount = 0

    $baseLen = $SrcDir.TrimEnd('\', '/').Length
    $sheetItems = New-Object System.Collections.ArrayList
    [int]$totalValidRows = 0

    $excel = $null
    try {
        $fileIdx = 0
        foreach ($file in $files) {
            $script:LastErrorFile = $file.FullName
            $fileIdx++
            $relPath = $file.FullName.Substring($baseLen).TrimStart('\', '/').Replace('\', '/')
            $relDir = $file.DirectoryName.Substring($baseLen).TrimStart('\', '/')
            $subFolders = if ($IncludeSubFolder -and -not [string]::IsNullOrEmpty($relDir)) {
                @($relDir -split '[\\/]')
            } else {
                @()
            }
            $groupKey = if ($IncludeSubFolder) { $relDir } else { "" }

            if ($StatusLabel) {
                $StatusLabel.Text = "処理中 ($fileIdx / $($files.Count)): $($file.Name)"
                [System.Windows.Forms.Application]::DoEvents()
            }

            $ext = $file.Extension.ToLower()
            $parsedFast = $false
            if ($ext -eq ".xlsx" -or $ext -eq ".xlsm") {
                try {
                    Invoke-ParseXlsxFast -File $file -RelPath $relPath -GroupKey $groupKey -SubFolders $subFolders `
                        -SkipHiddenSheet $SkipHiddenSheet -SkipHiddenRow $SkipHiddenRow `
                        -FileIdx $fileIdx -TotalFiles $files.Count -StatusLabel $StatusLabel `
                        -SheetItems $sheetItems -TotalValidRows ([ref]$totalValidRows)
                    $parsedFast = $true
                    $fastOkCount++
                    $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                    [System.IO.File]::AppendAllText($logOutPath, "[$ts] [OK:高速読込] $relPath`r`n", $utf8NoBom)
                } catch {
                    $parsedFast = $false
                    $fallbackCount++
                    $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                    $ex = $_.Exception
                    $errSb = New-Object System.Text.StringBuilder
                    $errSb.AppendLine("[$ts] [FALLBACK:高速読込不可 -> Excel COM] $relPath") | Out-Null
                    $curEx = $ex
                    $depth = 0
                    while ($null -ne $curEx) {
                        $errSb.AppendLine("  Exception[$depth] ($($curEx.GetType().FullName)): $($curEx.Message)") | Out-Null
                        if (-not [string]::IsNullOrWhiteSpace($curEx.StackTrace)) {
                            $errSb.AppendLine("  StackTrace[$depth]:") | Out-Null
                            $errSb.AppendLine($curEx.StackTrace) | Out-Null
                        }
                        $curEx = $curEx.InnerException
                        $depth++
                    }
                    if (-not [string]::IsNullOrWhiteSpace($_.ScriptStackTrace)) {
                        $errSb.AppendLine("  ScriptStackTrace: $($_.ScriptStackTrace)") | Out-Null
                    }
                    [System.IO.File]::AppendAllText($logOutPath, $errSb.ToString(), $utf8NoBom)

                    if ($StatusLabel) {
                        $StatusLabel.Text = "高速読込不可のためExcel経由で処理中 ($fileIdx / $($files.Count)): $($file.Name)"
                        [System.Windows.Forms.Application]::DoEvents()
                    }
                }
            } else {
                $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                [System.IO.File]::AppendAllText($logOutPath, "[$ts] [INFO:COM読込($ext)] $relPath`r`n", $utf8NoBom)
            }

            if ($parsedFast) { continue }

            # .xls または OpenXML 解析失敗時は Excel COM へフォールバック（遅延起動）
            if ($null -eq $excel) {
                $excel = New-Object -ComObject Excel.Application
                $excel.Visible = $false
                $excel.DisplayAlerts = $false
                $excel.ScreenUpdating = $false
                $excel.EnableEvents = $false
            }

            $wb = $null
            try {
                # UpdateLinks=0, ReadOnly=$true
                $wb = $excel.Workbooks.Open($file.FullName, 0, $true)
                try { $excel.Calculation = -4135 } catch { } # xlCalculationManual

                $comGlobalNames = New-Object System.Collections.Generic.List[string]
                $comSheetNamesMap = @{}
                $comGlobalNamesEmitted = $false

                # 名前の定義 (COM)
                try {
                    foreach ($nm in $wb.Names) {
                        $dName = [string]$nm.Name
                        $refTo = [string]$nm.RefersTo
                        $targetSheetKey = $null
                        $scopeNote = "ブック全体"
                        if ($dName.Contains("!")) {
                            $bangIdx = $dName.IndexOf("!")
                            $targetSheetKey = $dName.Substring(0, $bangIdx).Trim("'")
                            $scopeNote = "シート固有"
                        }
                        if ($nm.Visible -eq $false) { $scopeNote += " / 非表示" }
                        $commentStr = ""
                        try { $commentStr = [string]$nm.Comment } catch { }
                        if ([string]::IsNullOrEmpty($commentStr)) { $commentStr = "-" }

                        $nmFields = @(
                            "名前の定義",
                            (Escape-CsvField -Text $dName),
                            (Escape-CsvField -Text $refTo),
                            (Escape-CsvField -Text $scopeNote),
                            (Escape-CsvField -Text $commentStr)
                        )
                        $nmLine = $nmFields -join ","
                        if ($null -ne $targetSheetKey) {
                            if (-not $comSheetNamesMap.ContainsKey($targetSheetKey)) {
                                $comSheetNamesMap[$targetSheetKey] = New-Object System.Collections.Generic.List[string]
                            }
                            $comSheetNamesMap[$targetSheetKey].Add($nmLine) | Out-Null
                        } else {
                            $comGlobalNames.Add($nmLine) | Out-Null
                        }
                    }
                } catch {
                    $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                    [System.IO.File]::AppendAllText($logOutPath, "[$ts] [WARN:名前の定義の取得失敗] $relPath / $sheetName : $($_.Exception.Message)`r`n", $utf8NoBom)
                }

                foreach ($ws in $wb.Worksheets) {
                    $sheetName = $ws.Name
                    $isSheetHidden = ($ws.Visible -ne -1) # -1 = xlSheetVisible
                    if ($SkipHiddenSheet -and $isSheetHidden) {
                        continue
                    }

                    $comSheetRulesList = New-Object System.Collections.Generic.List[string]
                    if ($comSheetNamesMap.ContainsKey($sheetName)) {
                        foreach ($nl in $comSheetNamesMap[$sheetName]) {
                            $comSheetRulesList.Add($nl) | Out-Null
                        }
                    }

                    # テーブル (ListObjects) の取得
                    try {
                        foreach ($lo in $ws.ListObjects) {
                            $loName = [string]$lo.DisplayName
                            if ([string]::IsNullOrEmpty($loName)) { $loName = [string]$lo.Name }
                            $loRange = $lo.Range.Address($false, $false)
                            $loCols = New-Object System.Collections.Generic.List[string]
                            foreach ($lc in $lo.ListColumns) {
                                $loCols.Add([string]$lc.Name)
                            }
                            $condCols = "列: " + ($loCols -join ", ")
                            if ($lo.ShowTotals -eq $true) { $condCols += " (集計行あり)" }
                            $loStyle = "-"
                            try { if ($lo.TableStyle) { $loStyle = [string]$lo.TableStyle.Name } } catch { }
                            $loFields = @(
                                "テーブル",
                                (Escape-CsvField -Text $loName),
                                (Escape-CsvField -Text $loRange),
                                (Escape-CsvField -Text $condCols),
                                (Escape-CsvField -Text ("スタイル: $loStyle"))
                            )
                            $comSheetRulesList.Add(($loFields -join ",")) | Out-Null
                        }
                    } catch {
                        $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                        [System.IO.File]::AppendAllText($logOutPath, "[$ts] [WARN:テーブルの取得失敗] $relPath / $sheetName : $($_.Exception.Message)`r`n", $utf8NoBom)
                    }

                    # 条件付き書式の取得 (重複除去)
                    try {
                        $cfDedup = New-Object System.Collections.Generic.HashSet[string]
                        $cfRange = $ws.Cells.SpecialCells(-4172) # xlCellTypeAllFormatConditions
                        if ($null -ne $cfRange) {
                            foreach ($area in $cfRange.Areas) {
                                $fcIdx = 0
                                foreach ($fc in $area.FormatConditions) {
                                    $fcIdx++
                                    $rowStr = Format-ComCfRuleRow -FcObj $fc -PriorityIndex $fcIdx
                                    if ($cfDedup.Add($rowStr)) {
                                        $comSheetRulesList.Add($rowStr) | Out-Null
                                    }
                                }
                            }
                        }
                    } catch {
                        $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                        [System.IO.File]::AppendAllText($logOutPath, "[$ts] [WARN:条件付き書式の取得失敗] $relPath / $sheetName : $($_.Exception.Message)`r`n", $utf8NoBom)
                    }

                    $usedRange = $ws.UsedRange
                    if ($null -eq $usedRange) {
                        # セルが無くても図形・グラフがあれば出力する
                        $preShapeSection = Get-ComSheetShapeSection -Worksheet $ws
                        $preChartSection = Get-ComSheetChartSection -Worksheet $ws
                        if ($preShapeSection.Length -gt 0 -or $preChartSection.Length -gt 0) {
                            $usedRange = $ws.Range("A1")
                        } else {
                            continue
                        }
                    }

                    $rowCount = $usedRange.Rows.Count
                    $colCount = $usedRange.Columns.Count
                    $startRow = $usedRange.Row
                    $startCol = $usedRange.Column

                    # 値と数式を2次元配列で一括取得
                    $val2     = $usedRange.Value2
                    $formula2 = $usedRange.Formula

                    # 入力されている最終行・最終列を算出（列全体などの入力規則上限用）
                    $maxUsedRow = 0
                    $maxUsedCol = 0
                    for ($r = 1; $r -le $rowCount; $r++) {
                        for ($c = $colCount; $c -ge 1; $c--) {
                            $v = if ($rowCount -eq 1 -and $colCount -eq 1) { $val2 } else { $val2[$r, $c] }
                            $f = if ($rowCount -eq 1 -and $colCount -eq 1) { $formula2 } else { $formula2[$r, $c] }
                            $hasV = ($null -ne $v -and -not [string]::IsNullOrWhiteSpace([string]$v))
                            $hasF = ($null -ne $f -and ($f -is [string]) -and $f.StartsWith("="))
                            if ($hasV -or $hasF) {
                                $ar = $startRow + $r - 1
                                $ac = $startCol + $c - 1
                                if ($ar -gt $maxUsedRow) { $maxUsedRow = $ar }
                                if ($ac -gt $maxUsedCol) { $maxUsedCol = $ac }
                            }
                        }
                    }

                    # データの入力規則を持つセルを事前に辞書化（最大入力範囲でクリップ）
                    $valRuleMap = @{}
                    try {
                        $dvRange = $ws.Cells.SpecialCells(-4174) # xlCellTypeAllValidation
                        if ($null -ne $dvRange) {
                            foreach ($area in $dvRange.Areas) {
                                $aRow1 = $area.Row
                                $aCol1 = $area.Column
                                $aRows = $area.Rows.Count
                                $aCols = $area.Columns.Count
                                $aRow2 = $aRow1 + $aRows - 1
                                $aCol2 = $aCol1 + $aCols - 1
                                if ($aRow1 -eq 1 -and $aRow2 -ge 1048576 -and $maxUsedRow -gt 0) { $aRow2 = $maxUsedRow }
                                if ($aCol1 -eq 1 -and $aCol2 -ge 16384 -and $maxUsedCol -gt 0) { $aCol2 = $maxUsedCol }
                                if ($aRow2 -gt $maxUsedRow -and $aRow2 -ge 100000 -and $maxUsedRow -gt 0) { $aRow2 = $maxUsedRow }
                                if ($aCol2 -gt $maxUsedCol -and $aCol2 -ge 1000 -and $maxUsedCol -gt 0) { $aCol2 = $maxUsedCol }

                                $areaRuleLabel = $null
                                try { $areaRuleLabel = Format-ComValidationLabel -ValidationObj $area.Validation } catch { }
                                for ($rr = $aRow1; $rr -le $aRow2; $rr++) {
                                    for ($cc = $aCol1; $cc -le $aCol2; $cc++) {
                                        $key = "${rr}_${cc}"
                                        $lbl = $areaRuleLabel
                                        if ([string]::IsNullOrEmpty($lbl)) {
                                            try { $lbl = Format-ComValidationLabel -ValidationObj $ws.Cells.Item($rr, $cc).Validation } catch { $lbl = "-" }
                                        }
                                        if ($lbl -and $lbl -ne "-") {
                                            $valRuleMap[$key] = $lbl
                                        }
                                    }
                                }
                            }
                        }
                    } catch {
                        $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                        [System.IO.File]::AppendAllText($logOutPath, "[$ts] [WARN:入力規則の取得失敗] $relPath / $sheetName : $($_.Exception.Message)`r`n", $utf8NoBom)
                    }

                    # 列情報（列記号・列幅・非表示）を事前キャッシュ
                    $colMetaList = New-Object System.Collections.ArrayList
                    $colWidths = New-Object string[] ($colCount + 1)
                    $colLetters = New-Object string[] ($colCount + 1)
                    for ($c = 1; $c -le $colCount; $c++) {
                        $absCol = $startCol + $c - 1
                        $colLetter = Convert-ColIndexToLetter -ColIndex $absCol
                        $colLetters[$c] = $colLetter
                        $colObj = $usedRange.Columns.Item($c)
                        $cw = [string]$colObj.ColumnWidth
                        $colHidden = if ($colObj.Hidden -eq $true) { "非表示" } else { "表示" }
                        $colWidths[$c] = $cw
                        $colMetaList.Add([PSCustomObject]@{
                            ColLetter = $colLetter
                            ColNum    = $absCol
                            Width     = $cw
                            Visible   = $colHidden
                        }) | Out-Null
                    }

                    $rowMetaList = New-Object System.Collections.ArrayList
                    $mergeSet = New-Object System.Collections.Generic.HashSet[string]
                    $mergeList = New-Object System.Collections.ArrayList
                    $displayCsvLines = New-Object System.Collections.Generic.List[string]
                    $detailCsvLines = New-Object System.Collections.Generic.List[string]
                    $seenDetailKeys = New-Object System.Collections.Generic.HashSet[string]

                    $validRowsInSheet = 0

                    for ($r = 1; $r -le $rowCount; $r++) {
                        if ($StatusLabel -and ($r % 100 -eq 0)) {
                            $StatusLabel.Text = "処理中(COM) ($fileIdx / $($files.Count)): $($file.Name) [$sheetName : $r / $rowCount 行]"
                            [System.Windows.Forms.Application]::DoEvents()
                        }

                        $absRow = $startRow + $r - 1
                        $rowObj = $usedRange.Rows.Item($r)
                        $isRowHidden = ($rowObj.Hidden -eq $true)

                        if ($SkipHiddenRow -and $isRowHidden) {
                            continue
                        }

                        $rowHeight = [string]$rowObj.RowHeight
                        $rowVisLabel = if ($isRowHidden) { "非表示" } else { "表示" }

                        # 行内の最後の非空セル（値または数式）を検索
                        $lastCol = 0
                        for ($c = $colCount; $c -ge 1; $c--) {
                            $v = if ($rowCount -eq 1 -and $colCount -eq 1) { $val2 } else { $val2[$r, $c] }
                            $f = if ($rowCount -eq 1 -and $colCount -eq 1) { $formula2 } else { $formula2[$r, $c] }
                            $hasV = ($null -ne $v -and -not [string]::IsNullOrWhiteSpace([string]$v))
                            $hasF = ($null -ne $f -and ($f -is [string]) -and $f.StartsWith("="))
                            if ($hasV -or $hasF) {
                                $lastCol = $c
                                break
                            }
                        }

                        $rowHasValRule = $false
                        for ($c = 1; $c -le $colCount; $c++) {
                            $absColCheck = $startCol + $c - 1
                            if ($valRuleMap.ContainsKey("${absRow}_${absColCheck}")) {
                                $rowHasValRule = $true
                                break
                            }
                        }

                        if ($lastCol -eq 0 -and -not $rowHasValRule) { continue }

                        if ($lastCol -gt 0) {
                            $rowMetaList.Add([PSCustomObject]@{
                                RowNum  = $absRow
                                Height  = $rowHeight
                                Visible = $rowVisLabel
                            }) | Out-Null
                            $rowFields = New-Object string[] $lastCol
                        }

                        $loopCols = [Math]::Max($lastCol, $colCount)
                        for ($c = 1; $c -le $loopCols; $c++) {
                            $absCol = $startCol + $c - 1
                            $cellKey = "${absRow}_${absCol}"
                            $valRuleStr = if ($valRuleMap.ContainsKey($cellKey)) { $valRuleMap[$cellKey] } else { "-" }

                            $v = if ($rowCount -eq 1 -and $colCount -eq 1) { $val2 } else { $val2[$r, $c] }
                            $f = if ($rowCount -eq 1 -and $colCount -eq 1) { $formula2 } else { $formula2[$r, $c] }
                            $rawStr = if ($null -eq $v) { "" } else { [string]$v }
                            $formulaStr = if ($null -ne $f -and ($f -is [string]) -and $f.StartsWith("=")) { $f } else { "" }

                            $hasContent = (-not [string]::IsNullOrWhiteSpace($rawStr)) -or (-not [string]::IsNullOrEmpty($formulaStr))

                            if (-not $hasContent -and $valRuleStr -eq "-") {
                                if ($c -le $lastCol) { $rowFields[$c - 1] = "" }
                                continue
                            }

                            $cell = $usedRange.Cells.Item($r, $c)
                            $disp = if ($hasContent) { [string]$cell.Text } else { "" }
                            if ($hasContent -and ([string]::IsNullOrWhiteSpace($disp) -or $disp -match "^#+$")) {
                                $disp = $rawStr
                            }
                            if ($c -le $lastCol) {
                                $rowFields[$c - 1] = if ($hasContent) { Escape-CsvField -Text $disp } else { "" }
                            }

                            $cellAddr = "$($colLetters[$c])$absRow"
                            $seenDetailKeys.Add($cellKey) | Out-Null

                            # 結合セル判定
                            $mergeAddr = ""
                            if ($cell.MergeCells -eq $true) {
                                $mergeArea = $cell.MergeArea
                                $mergeAddr = $mergeArea.Address($false, $false)
                                if ($mergeSet.Add($mergeAddr)) {
                                    $mStartRow = $mergeArea.Row
                                    $mStartCol = $mergeArea.Column
                                    $mRows = $mergeArea.Rows.Count
                                    $mCols = $mergeArea.Columns.Count
                                    $mEndRow = $mStartRow + $mRows - 1
                                    $mEndCol = $mStartCol + $mCols - 1
                                    $mStartAddr = "$(Convert-ColIndexToLetter -ColIndex $mStartCol)$mStartRow"
                                    $mEndAddr   = "$(Convert-ColIndexToLetter -ColIndex $mEndCol)$mEndRow"
                                    $mergeList.Add([PSCustomObject]@{
                                        Address   = $mergeAddr
                                        StartCell = $mStartAddr
                                        EndCell   = $mEndAddr
                                        Rows      = $mRows
                                        Cols      = $mCols
                                    }) | Out-Null
                                }
                            }

                            $styleInfo = Get-FormattedCellContentAndStyles -Cell $cell -RawText $disp
                            $numFormat = [string]$cell.NumberFormatLocal
                            $fontName  = [string]$cell.Font.Name
                            $fontSize  = [string]$cell.Font.Size
                            $isBold    = if ($cell.Font.Bold -eq $true) { "太字" } else { "-" }
                            $isItalic  = if ($cell.Font.Italic -eq $true) { "斜体" } else { "-" }

                            $bgHex = "-"
                            if ($cell.Interior.ColorIndex -ne -4142) {
                                $hx = Convert-ExcelColorToHex -ExcelColor $cell.Interior.Color
                                if ($hx) { $bgHex = Format-ColorLabel -Hex $hx }
                            }

                            $hAlign = Get-AlignmentLabel -AlignVal $cell.HorizontalAlignment -Axis "H"
                            $vAlign = Get-AlignmentLabel -AlignVal $cell.VerticalAlignment -Axis "V"
                            $wrapLabel = if ($cell.WrapText -eq $true) { "折り返し" } else { "-" }

                            $detailFields = @(
                                (Escape-CsvField -Text $cellAddr),
                                [string]$absRow,
                                [string]$absCol,
                                (Escape-CsvField -Text $disp),
                                (Escape-CsvField -Text $formulaStr),
                                (Escape-CsvField -Text $numFormat),
                                (Escape-CsvField -Text $styleInfo.FontColor),
                                (Escape-CsvField -Text $bgHex),
                                (Escape-CsvField -Text $fontName),
                                (Escape-CsvField -Text $fontSize),
                                $isBold,
                                $isItalic,
                                (Escape-CsvField -Text $styleInfo.Strike),
                                (Escape-CsvField -Text $hAlign),
                                (Escape-CsvField -Text $vAlign),
                                $wrapLabel,
                                (Escape-CsvField -Text $mergeAddr),
                                $rowHeight,
                                $colWidths[$c],
                                (Escape-CsvField -Text $valRuleStr)
                            )
                            $detailCsvLines.Add(($detailFields -join ",")) | Out-Null
                        }

                        if ($lastCol -gt 0) {
                            $displayCsvLines.Add(($rowFields -join ",")) | Out-Null
                            $validRowsInSheet++
                            $totalValidRows++
                        }
                    }

                    # UsedRange外の入力規則セルも補完
                    foreach ($kv in $valRuleMap.GetEnumerator()) {
                        if ($seenDetailKeys.Contains($kv.Key)) { continue }
                        $partsKey = $kv.Key -split '_'
                        $rr = [int]$partsKey[0]
                        $cc = [int]$partsKey[1]
                        if ($SkipHiddenRow -and ($ws.Rows.Item($rr).Hidden -eq $true)) { continue }
                        $cellAddr = "$(Convert-ColIndexToLetter -ColIndex $cc)$rr"
                        $rH = [string]$ws.Rows.Item($rr).RowHeight
                        $cW = [string]$ws.Columns.Item($cc).ColumnWidth
                        $detailFields = @(
                            $cellAddr, [string]$rr, [string]$cc, "", "", "General", "-", "-", "", "", "-", "-", "なし", "-", "-", "-", "", $rH, $cW, (Escape-CsvField -Text $kv.Value)
                        )
                        $detailCsvLines.Add(($detailFields -join ",")) | Out-Null
                    }

                    # 図形・画像 (COM Shapes)
                    $comShapeSection = Get-ComSheetShapeSection -Worksheet $ws
                    $comChartSection = Get-ComSheetChartSection -Worksheet $ws
                    if ($validRowsInSheet -gt 0 -or $detailCsvLines.Count -gt 0 -or $comSheetRulesList.Count -gt 0 -or (-not $comGlobalNamesEmitted -and $comGlobalNames.Count -gt 0) -or $comShapeSection.Length -gt 0 -or $comChartSection.Length -gt 0) {
                        if (-not $comGlobalNamesEmitted -and $comGlobalNames.Count -gt 0) {
                            $comSheetRulesList.InsertRange(0, $comGlobalNames)
                            $comGlobalNamesEmitted = $true
                        }
                        $sheetSb = New-Object System.Text.StringBuilder
                        $sheetStateTag = if ($isSheetHidden) { " [非表示シート]" } else { "" }
                        $sheetSb.AppendLine("【$relPath】【$sheetName】$sheetStateTag") | Out-Null

                        # 1. 表示値（従来のCSV形式）
                        $sheetSb.AppendLine("[表示値]") | Out-Null
                        foreach ($line in $displayCsvLines) {
                            $sheetSb.AppendLine($line) | Out-Null
                        }
                        $sheetSb.AppendLine("") | Out-Null

                        # 2. セル詳細（表示値・数式・書式・結合・行高・列幅・入力規則）
                        $sheetSb.AppendLine("[セル詳細]") | Out-Null
                        $sheetSb.AppendLine("アドレス,行番号,列番号,表示値,数式,表示形式,文字色,背景色,フォント,サイズ,太字,斜体,取り消し線,横配置,縦配置,折り返し,結合セルアドレス,行高,列幅,入力規則") | Out-Null
                        foreach ($dLine in $detailCsvLines) {
                            $sheetSb.AppendLine($dLine) | Out-Null
                        }
                        $sheetSb.AppendLine("") | Out-Null

                        # 3. 列の長さ（列幅）
                        $sheetSb.AppendLine("[列幅]") | Out-Null
                        $sheetSb.AppendLine("列,列番号,列幅,表示状態") | Out-Null
                        foreach ($cm in $colMetaList) {
                            $sheetSb.AppendLine("$($cm.ColLetter),$($cm.ColNum),$($cm.Width),$($cm.Visible)") | Out-Null
                        }
                        $sheetSb.AppendLine("") | Out-Null

                        # 4. 行の長さ（行高）
                        $sheetSb.AppendLine("[行高]") | Out-Null
                        $sheetSb.AppendLine("行番号,行高,表示状態") | Out-Null
                        foreach ($rm in $rowMetaList) {
                            $sheetSb.AppendLine("$($rm.RowNum),$($rm.Height),$($rm.Visible)") | Out-Null
                        }
                        $sheetSb.AppendLine("") | Out-Null

                        # 5. 結合セル一覧
                        $sheetSb.AppendLine("[結合セル]") | Out-Null
                        $sheetSb.AppendLine("結合セルアドレス,開始セル,終了セル,行数,列数") | Out-Null
                        foreach ($mg in $mergeList) {
                            $sheetSb.AppendLine("$(Escape-CsvField -Text $mg.Address),$($mg.StartCell),$($mg.EndCell),$($mg.Rows),$($mg.Cols)") | Out-Null
                        }
                        $sheetSb.AppendLine("") | Out-Null

                        # 6. 条件付き書式・範囲設定一覧
                        $sheetSb.AppendLine("[条件付き書式・範囲設定]") | Out-Null
                        $sheetSb.AppendLine("設定種別,名前・優先順,対象範囲,条件・参照先,設定書式・備考") | Out-Null
                        foreach ($rl in $comSheetRulesList) {
                            $sheetSb.AppendLine($rl) | Out-Null
                        }
                        $sheetSb.AppendLine("") | Out-Null

                        # 7. 図形・画像
                        if ($comShapeSection.Length -gt 0) {
                            $sheetSb.Append($comShapeSection) | Out-Null
                        }
                        # 8. グラフ
                        if ($comChartSection.Length -gt 0) {
                            $sheetSb.Append($comChartSection) | Out-Null
                        }

                        $block = $sheetSb.ToString()
                        $item = [PSCustomObject]@{
                            OutFile    = ""
                            GroupKey   = $groupKey
                            SubFolders = $subFolders
                            RelPath    = $relPath
                            BookName   = $file.Name
                            SheetName  = $sheetName
                            RowCount   = $validRowsInSheet
                            Chars      = $block.Length
                            Block      = $block
                        }
                        $sheetItems.Add($item) | Out-Null
                    }
                }


                $comOkCount++
            } catch {
                $comErrCount++
                $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                $comEx = $_.Exception
                $comErrMsg = "[$ts] [ERROR:COM処理失敗] $relPath`r`n  Exception: $($comEx.Message)`r`n"
                [System.IO.File]::AppendAllText($logOutPath, $comErrMsg, $utf8NoBom)
                # このファイルは失敗として記録し、残りのファイルの処理を続ける
            } finally {
                if ($null -ne $wb) {
                    $wb.Close($false)
                    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null
                }
            }
        }
    } finally {
        if ($null -ne $excel) {
            $excel.Quit()
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }

    if ($sheetItems.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("出力対象の有効セルが見つかりませんでした。", "情報") | Out-Null
        return
    }

    # ===== 埋め込み画像 PDF 出力: 画像参照先に IMG-xxxx を付け、画像を収集する =====
    $script:ImgPdfExporter = $null
    if ($ExportImagesToPdf -and $PdfMode -eq "Image") {
        try {
            $script:ImgPdfExporter = New-Object ExcelImagePdfExporter
            if ($null -eq $ImgPdfOptions) { $ImgPdfOptions = New-Object ExcelImgPdfOptions }
            foreach ($imgItem in $sheetItems) {
                $wbPath = Join-Path $SrcDir ($imgItem.RelPath -replace '/', '\')
                $extLower = [System.IO.Path]::GetExtension($wbPath).ToLower()
                if ($extLower -ne ".xlsx" -and $extLower -ne ".xlsm") { continue }
                $newBlock = $script:ImgPdfExporter.ProcessBlock([string]$imgItem.Block, $wbPath, [string]$imgItem.RelPath, [string]$imgItem.SheetName, [int]$ImgPdfOptions.JpegQuality, [int]$ImgPdfOptions.MaxWidthPx)
                $imgItem.Block = $newBlock
                $imgItem.Chars = $newBlock.Length
            }
        } catch {
            $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
            [System.IO.File]::AppendAllText($logOutPath, "[$ts] [WARN:画像PDF] 画像の収集に失敗しました: $($_.Exception.Message)`r`n", $utf8NoBom)
        }
    }

    # ===== 軽量txt出力: PDF 用の画像収集が終わったあと、txt 本文だけを軽量にする =====
    if ($Lightweight) {
        Convert-V10SheetItemsToLightweight -SrcDir $SrcDir -SheetItems $sheetItems -SkipHiddenSheet $SkipHiddenSheet -SkipHiddenRow $SkipHiddenRow -LogOutPath $logOutPath -LogEncoding $utf8NoBom
    }

    $groupKeys = New-Object System.Collections.Generic.List[string]
    $groupMap = @{}
    foreach ($item in $sheetItems) {
        $gk = $item.GroupKey
        if (-not $groupMap.ContainsKey($gk)) {
            $groupKeys.Add($gk)
            $groupMap[$gk] = New-Object System.Collections.ArrayList
        }
        $groupMap[$gk].Add($item) | Out-Null
    }

    $allIndex = New-Object System.Collections.ArrayList
    $partStats = New-Object System.Collections.ArrayList

    foreach ($gk in $groupKeys) {
        $groupItems = $groupMap[$gk]
        $subFolders = $groupItems[0].SubFolders
        [int64]$groupTotalChars = 0
        foreach ($gi in $groupItems) {
            $groupTotalChars += $gi.Chars
        }

        $actualParts = [Math]::Min($TargetCount, $groupItems.Count)
        $sb = New-Object System.Text.StringBuilder
        $partEntries = New-Object System.Collections.ArrayList

        [int64]$remainingChars = $groupTotalChars
        [int]$remainingParts = $actualParts
        [int64]$currentChars = 0
        $partNum = 1

        for ($i = 0; $i -lt $groupItems.Count; $i++) {
            $item = $groupItems[$i]
            $remItems = $groupItems.Count - $i

            if ($partEntries.Count -gt 0 -and $remainingParts -gt 1) {
                $targetChars = [double]$remainingChars / $remainingParts
                $needForceSplit = ($remItems -le ($remainingParts - 1))
                $isCloseToTarget = ($currentChars -ge $targetChars) -or (($currentChars + $item.Chars - $targetChars) -gt ($targetChars - $currentChars))

                if ($needForceSplit -or $isCloseToTarget) {
                    $stat = Write-PartFile -OutDir $OutDir -Prefix $Prefix -SubFolders $subFolders -PartNum $partNum -BodySb $sb -PartEntries $partEntries -Encoding $txtEncoding
                    $partStats.Add($stat) | Out-Null
                    foreach ($pe in $partEntries) {
                        $pe.OutFile = $stat.FileName
                        $allIndex.Add($pe) | Out-Null
                    }
                    $remainingChars -= $currentChars
                    $remainingParts--
                    $partNum++
                    $sb.Clear() | Out-Null
                    $partEntries.Clear()
                    $currentChars = 0
                }
            }

            $sb.Append($item.Block) | Out-Null
            $partEntries.Add($item) | Out-Null
            $currentChars += $item.Chars
        }

        if ($partEntries.Count -gt 0) {
            $stat = Write-PartFile -OutDir $OutDir -Prefix $Prefix -SubFolders $subFolders -PartNum $partNum -BodySb $sb -PartEntries $partEntries -Encoding $txtEncoding
            $partStats.Add($stat) | Out-Null
            foreach ($pe in $partEntries) {
                $pe.OutFile = $stat.FileName
                $allIndex.Add($pe) | Out-Null
            }
        }
    }

    $maxBytes = ($partStats | Measure-Object -Property Bytes -Maximum).Maximum
    $maxChars = ($partStats | Measure-Object -Property Chars -Maximum).Maximum
    $maxWords = ($partStats | Measure-Object -Property Words -Maximum).Maximum
    $maxMB = [math]::Round($maxBytes / 1MB, 2)

    $indexFileName = Build-OutputFileName -Prefix $Prefix -SubFolders $null -BaseFileName "00_excel_index.txt"
    $indexSb = New-Object System.Text.StringBuilder
    $indexSb.AppendLine("# Excel設計書 CSV変換インデックス") | Out-Null
    $indexSb.AppendLine("") | Out-Null
    $indexSb.AppendLine("- **対象フォルダ**: ``$SrcDir``") | Out-Null
    $indexSb.AppendLine("- **対象ブック数**: $($files.Count) 件") | Out-Null
    $indexSb.AppendLine("- **対象シート数**: $($sheetItems.Count) 件") | Out-Null
    $indexSb.AppendLine("- **総有効行数**: $totalValidRows 行") | Out-Null
    $indexSb.AppendLine("- **出力分割ファイル数**: $($partStats.Count) 件（指定: $TargetCount 件）") | Out-Null
    $indexSb.AppendLine("- **処理ログ**: ``$logFileName`` (高速読込: $fastOkCount 件 / COMフォールバック: $fallbackCount 件)") | Out-Null
    $indexSb.AppendLine("- **1ファイル最大**: $maxMB MB / $maxChars 文字 / 推定 $maxWords 語") | Out-Null
    $indexSb.AppendLine("") | Out-Null
    $indexSb.AppendLine("| 出力ファイル | ワークブックパス | シート名 | 有効行数 | 文字数 |") | Out-Null
    $indexSb.AppendLine("| --- | --- | --- | ---: | ---: |") | Out-Null
    foreach ($item in $allIndex) {
        $safeSheet = Escape-MarkdownCell -Text $item.SheetName
        $indexSb.AppendLine("| $($item.OutFile) | $($item.RelPath) | $safeSheet | $($item.RowCount) | $($item.Chars) |") | Out-Null
    }
    $indexPath = Join-Path $OutDir $indexFileName
    [System.IO.File]::WriteAllText($indexPath, $indexSb.ToString(), $txtEncoding)

    $endStamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    [System.IO.File]::AppendAllText($logOutPath, "`r`n=== 処理完了 ($endStamp) ===`r`n高速読込成功: $fastOkCount 件 / 高速読込不可(COM切替): $fallbackCount 件 / COMエラー: $comErrCount 件`r`n", $utf8NoBom)

    $script:ImgPdfSummary = ""
    if ($ExportImagesToPdf -and $PdfMode -eq "Sheet") {
        try {
            if ($null -eq $SheetPdfOptions) { $SheetPdfOptions = New-Object ExcelSheetPdfOptions }
            $sheetRes = Invoke-ExcelSheetPdfExport -Files $files -Prefix $Prefix -SrcDir $SrcDir -OutDir $OutDir -SheetPdfOpt $SheetPdfOptions -LogOutPath $logOutPath -StatusLabel $StatusLabel
            $rawKB = [Math]::Round($sheetRes.TotalRawBytes / 1024.0, 1)
            $outKB = [Math]::Round($sheetRes.TotalOutputBytes / 1024.0, 1)
            $pdfNames = ($sheetRes.WrittenPdfPaths | ForEach-Object { Split-Path -Leaf $_ }) -join ", "
            $script:ImgPdfSummary = "`n有効シート全体PDF: シート " + $sheetRes.ExportedSheetCount + " 件 (スキップ " + $sheetRes.SkippedSheetCount + " 件) / " + $sheetRes.TotalPages + " 頁 / 容量 " + $rawKB + "KB -> " + $outKB + "KB / PDF " + $sheetRes.WrittenPdfPaths.Count + " ファイル" + $(if ($pdfNames) { " (" + $pdfNames + ")" } else { "" })
            if ($sheetRes.IndexCsvPath) { $script:ImgPdfSummary += "`nPDFシート一覧: " + (Split-Path -Leaf $sheetRes.IndexCsvPath) }
        } catch {
            $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
            $utf8Log = New-Object System.Text.UTF8Encoding($true)
            [System.IO.File]::AppendAllText($logOutPath, "[$ts] [ERROR:シートPDF] PDF の作成に失敗しました: $($_.Exception.Message)`r`n", $utf8Log)
            $script:ImgPdfSummary = "`n有効シート全体PDF: 作成に失敗しました (" + $_.Exception.Message + ")"
        }
    } elseif ($ExportImagesToPdf -and $PdfMode -eq "Image" -and $null -ne $script:ImgPdfExporter) {
        try {
            $imgLog = $script:ImgPdfExporter.LogText
            if ($imgLog) { [System.IO.File]::AppendAllText($logOutPath, $imgLog, $utf8NoBom) }
            $pdfList = @()
            if ($script:ImgPdfExporter.ImageCount -gt 0) {
                try { Invoke-ExcelImageOverlayCapture -Exporter $script:ImgPdfExporter -LogPath $logOutPath -LogEncoding $utf8NoBom } catch { }
                $pdfList = @($script:ImgPdfExporter.WriteOutputs($OutDir, $Prefix, $ImgPdfOptions))
            }
            $pdfNames = (($pdfList | ForEach-Object { Split-Path -Leaf $_ }) -join ", ")
            $imgSummaryLine = "埋め込み画像PDF: 画像 " + $script:ImgPdfExporter.ImageCount + " 件 / スキップ " + $script:ImgPdfExporter.SkippedCount + " 件 / PDF " + $pdfList.Count + " ファイル" + $(if ($pdfNames) { " (" + $pdfNames + ")" } else { "" })
            [System.IO.File]::AppendAllText($logOutPath, $imgSummaryLine + "`r`n", $utf8NoBom)
            $script:ImgPdfSummary = "`n" + $imgSummaryLine
            if ($script:ImgPdfExporter.ImageCount -gt 0) { $script:ImgPdfSummary += "`n画像一覧: " + (Split-Path -Leaf $script:ImgPdfExporter.IndexPath) }
        } catch {
            $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
            [System.IO.File]::AppendAllText($logOutPath, "[$ts] [ERROR:画像PDF] PDF の作成に失敗しました: $($_.Exception.Message)`r`n", $utf8NoBom)
            $script:ImgPdfSummary = "`n埋め込み画像PDF: 作成に失敗しました (" + $_.Exception.Message + ")"
        }
    }

    if ($StatusLabel) { $StatusLabel.Text = "完了しました。" }

    $warnMsg = ""
    if ($maxWords -gt 480000 -or $maxMB -gt 190) {
        $warnMsg = "`n`n【注意】1ファイルあたりの推定語数またはサイズ上限（50万語 / 200MB）に近づいています。出力ファイル数を増やすなど調整してください。"
    }

    [System.Windows.Forms.MessageBox]::Show(
        "処理が完了しました。`n対象ブック数: $($files.Count) 件`n対象シート数: $($sheetItems.Count) 件`n総有効行数: $totalValidRows 行`n出力ファイル数: $($partStats.Count) 件`n高速読込: $fastOkCount 件 / COMフォールバック: $fallbackCount 件`nCOM読込成功: $comOkCount 件 / COM読込失敗: $comErrCount 件`n1ファイル最大: $maxMB MB / $maxChars 文字 / 推定 $maxWords 語`n処理ログ: $logOutPath`nインデックス: $indexFileName`n保存先: $OutDir$warnMsg$($script:ImgPdfSummary)",
        "完了"
    ) | Out-Null
}

# --- 前回設定の読み込み ---
$cfg = Load-Config

# --- GUI フォーム構築 ---
function Get-ImgPdfCfg {
    param([string]$Name, $Default)
    if ($null -ne $cfg -and $null -ne $cfg.PSObject.Properties[$Name] -and $null -ne $cfg.$Name) {
        return $cfg.$Name
    }
    return $Default
}

$form = New-Object System.Windows.Forms.Form
$form.Text = "Excel設計書 CSV化・分割ツール v10 (詳細・高速版)"
$form.Size = New-Object System.Drawing.Size(580, 623)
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
    $selected = [ModernFolderPickerExcel]::ShowDialog("Excelファイルを含む対象フォルダを選択してください（サブフォルダ含む）", $txtSrc.Text.Trim())
    if ($selected) { $txtSrc.Text = $selected }
})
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
})
$form.Controls.Add($btnOut)

$lblPrefix = New-Object System.Windows.Forms.Label
$lblPrefix.Text = "接頭辞 (任意):"
$lblPrefix.Location = New-Object System.Drawing.Point(15, 92)
$lblPrefix.Size = New-Object System.Drawing.Size(100, 20)
$form.Controls.Add($lblPrefix)

$txtPrefix = New-Object System.Windows.Forms.TextBox
$txtPrefix.Location = New-Object System.Drawing.Point(120, 90)
$txtPrefix.Size = New-Object System.Drawing.Size(150, 22)
if ($cfg -and $cfg.Prefix) { $txtPrefix.Text = [string]$cfg.Prefix }
$form.Controls.Add($txtPrefix)

$chkIncludeSubFolder = New-Object System.Windows.Forms.CheckBox
$chkIncludeSubFolder.Text = "出力ファイル名にサブフォルダ名を含める"
$chkIncludeSubFolder.Location = New-Object System.Drawing.Point(285, 91)
$chkIncludeSubFolder.Size = New-Object System.Drawing.Size(270, 22)
$chkIncludeSubFolder.Checked = if ($null -ne $cfg -and $null -ne $cfg.IncludeSubFolder) { [bool]$cfg.IncludeSubFolder } else { $true }
$form.Controls.Add($chkIncludeSubFolder)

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

$chkSkipHiddenSheet = New-Object System.Windows.Forms.CheckBox
$chkSkipHiddenSheet.Text = "非表示シートを除外する"
$chkSkipHiddenSheet.Location = New-Object System.Drawing.Point(120, 160)
$chkSkipHiddenSheet.Size = New-Object System.Drawing.Size(200, 22)
$chkSkipHiddenSheet.Checked = if ($null -ne $cfg -and $null -ne $cfg.SkipHiddenSheet) { [bool]$cfg.SkipHiddenSheet } else { $true }
$form.Controls.Add($chkSkipHiddenSheet)

$chkSkipHiddenRow = New-Object System.Windows.Forms.CheckBox
$chkSkipHiddenRow.Text = "非表示行を除外する"
$chkSkipHiddenRow.Location = New-Object System.Drawing.Point(330, 160)
$chkSkipHiddenRow.Size = New-Object System.Drawing.Size(200, 22)
$chkSkipHiddenRow.Checked = if ($null -ne $cfg -and $null -ne $cfg.SkipHiddenRow) { [bool]$cfg.SkipHiddenRow } else { $false }
$form.Controls.Add($chkSkipHiddenRow)

$chkIncludeXlsm = New-Object System.Windows.Forms.CheckBox
$chkIncludeXlsm.Text = ".xlsm（マクロ有効ブック）を対象に含める"
$chkIncludeXlsm.Location = New-Object System.Drawing.Point(120, 187)
$chkIncludeXlsm.Size = New-Object System.Drawing.Size(320, 22)
$chkIncludeXlsm.Checked = if ($null -ne $cfg -and $null -ne $cfg.IncludeXlsm) { [bool]$cfg.IncludeXlsm } else { $false }
$form.Controls.Add($chkIncludeXlsm)

$chkLightweight = New-Object System.Windows.Forms.CheckBox
$chkLightweight.Text = "軽量出力（値・数式・取り消し線・文字色・背景色・太字のみ）"
$chkLightweight.Location = New-Object System.Drawing.Point(120, 214)
$chkLightweight.Size = New-Object System.Drawing.Size(440, 22)
$chkLightweight.Checked = $false
$form.Controls.Add($chkLightweight)

# --- PDF 出力（NotebookLM向け・しおり付き・自動分割） ---
$grpImgPdf = New-Object System.Windows.Forms.GroupBox
$grpImgPdf.Text = "PDF 出力（NotebookLM向け・しおり付き・自動分割）"
$grpImgPdf.Location = New-Object System.Drawing.Point(15, 246)
$grpImgPdf.Size = New-Object System.Drawing.Size(545, 222)
$form.Controls.Add($grpImgPdf)

$chkImgPdf = New-Object System.Windows.Forms.CheckBox
$chkImgPdf.Text = "しおり付きPDFを出力する"
$chkImgPdf.Location = New-Object System.Drawing.Point(12, 20)
$chkImgPdf.Size = New-Object System.Drawing.Size(185, 22)
$chkImgPdf.Checked = [bool](Get-ImgPdfCfg -Name "ExportImagesToPdf" -Default $true)
$grpImgPdf.Controls.Add($chkImgPdf)

$cmbPdfMode = New-Object System.Windows.Forms.ComboBox
$cmbPdfMode.DropDownStyle = "DropDownList"
$cmbPdfMode.Location = New-Object System.Drawing.Point(202, 19)
$cmbPdfMode.Size = New-Object System.Drawing.Size(332, 22)
[void]$cmbPdfMode.Items.Add("有効シート全体PDF（既定・しおり＋自動分割）")
[void]$cmbPdfMode.Items.Add("切り抜き画像のみPDF（従来・IMG-XXXX）")
$savedPdfMode = [string](Get-ImgPdfCfg -Name "PdfMode" -Default "Sheet")
$cmbPdfMode.SelectedIndex = if ($savedPdfMode -eq "Image") { 1 } else { 0 }
$grpImgPdf.Controls.Add($cmbPdfMode)

$chkSheetPdfOnlyVisual = New-Object System.Windows.Forms.CheckBox
$chkSheetPdfOnlyVisual.Text = "図形・画像・グラフがあるシートのみPDF出力"
$chkSheetPdfOnlyVisual.Location = New-Object System.Drawing.Point(12, 48)
$chkSheetPdfOnlyVisual.Size = New-Object System.Drawing.Size(282, 22)
$chkSheetPdfOnlyVisual.Checked = [bool](Get-ImgPdfCfg -Name "SheetPdfOnlyVisual" -Default $true)
$grpImgPdf.Controls.Add($chkSheetPdfOnlyVisual)

$chkSheetPdfFitWidth = New-Object System.Windows.Forms.CheckBox
$chkSheetPdfFitWidth.Text = "横幅1ページに収める（広大時は自動分割）"
$chkSheetPdfFitWidth.Location = New-Object System.Drawing.Point(296, 48)
$chkSheetPdfFitWidth.Size = New-Object System.Drawing.Size(244, 22)
$chkSheetPdfFitWidth.Checked = [bool](Get-ImgPdfCfg -Name "SheetPdfFitWidth" -Default $true)
$grpImgPdf.Controls.Add($chkSheetPdfFitWidth)

$chkSheetPdfIncludeHidden = New-Object System.Windows.Forms.CheckBox
$chkSheetPdfIncludeHidden.Text = "非表示シートも含める"
$chkSheetPdfIncludeHidden.Location = New-Object System.Drawing.Point(12, 74)
$chkSheetPdfIncludeHidden.Size = New-Object System.Drawing.Size(155, 22)
$chkSheetPdfIncludeHidden.Checked = [bool](Get-ImgPdfCfg -Name "SheetPdfIncludeHidden" -Default $false)
$grpImgPdf.Controls.Add($chkSheetPdfIncludeHidden)

$lblSheetPdfQ = New-Object System.Windows.Forms.Label
$lblSheetPdfQ.Text = "画像JPEG品質:"
$lblSheetPdfQ.Location = New-Object System.Drawing.Point(172, 77)
$lblSheetPdfQ.Size = New-Object System.Drawing.Size(90, 20)
$grpImgPdf.Controls.Add($lblSheetPdfQ)

$txtSheetPdfQ = New-Object System.Windows.Forms.TextBox
$txtSheetPdfQ.Location = New-Object System.Drawing.Point(264, 74)
$txtSheetPdfQ.Size = New-Object System.Drawing.Size(40, 22)
$txtSheetPdfQ.Text = [string](Get-ImgPdfCfg -Name "SheetPdfJpegQuality" -Default "80")
$grpImgPdf.Controls.Add($txtSheetPdfQ)

$lblSheetPdfMaxW = New-Object System.Windows.Forms.Label
$lblSheetPdfMaxW.Text = "最大画像幅px (0=原寸):"
$lblSheetPdfMaxW.Location = New-Object System.Drawing.Point(312, 77)
$lblSheetPdfMaxW.Size = New-Object System.Drawing.Size(145, 20)
$grpImgPdf.Controls.Add($lblSheetPdfMaxW)

$txtSheetPdfMaxW = New-Object System.Windows.Forms.TextBox
$txtSheetPdfMaxW.Location = New-Object System.Drawing.Point(458, 74)
$txtSheetPdfMaxW.Size = New-Object System.Drawing.Size(55, 22)
$txtSheetPdfMaxW.Text = [string](Get-ImgPdfCfg -Name "SheetPdfMaxImageWidthPx" -Default "1600")
$grpImgPdf.Controls.Add($txtSheetPdfMaxW)

$lblSheetPdfMaxPages = New-Object System.Windows.Forms.Label
$lblSheetPdfMaxPages.Text = "最大ページ (0=無制限):"
$lblSheetPdfMaxPages.Location = New-Object System.Drawing.Point(12, 105)
$lblSheetPdfMaxPages.Size = New-Object System.Drawing.Size(135, 20)
$grpImgPdf.Controls.Add($lblSheetPdfMaxPages)

$txtSheetPdfMaxPages = New-Object System.Windows.Forms.TextBox
$txtSheetPdfMaxPages.Location = New-Object System.Drawing.Point(148, 102)
$txtSheetPdfMaxPages.Size = New-Object System.Drawing.Size(50, 22)
$txtSheetPdfMaxPages.Text = [string](Get-ImgPdfCfg -Name "SheetPdfMaxPages" -Default "100")
$grpImgPdf.Controls.Add($txtSheetPdfMaxPages)

$lblSheetPdfMaxMB = New-Object System.Windows.Forms.Label
$lblSheetPdfMaxMB.Text = "最大MB (0=無制限):"
$lblSheetPdfMaxMB.Location = New-Object System.Drawing.Point(212, 105)
$lblSheetPdfMaxMB.Size = New-Object System.Drawing.Size(118, 20)
$grpImgPdf.Controls.Add($lblSheetPdfMaxMB)

$txtSheetPdfMaxMB = New-Object System.Windows.Forms.TextBox
$txtSheetPdfMaxMB.Location = New-Object System.Drawing.Point(332, 102)
$txtSheetPdfMaxMB.Size = New-Object System.Drawing.Size(50, 22)
$txtSheetPdfMaxMB.Text = [string](Get-ImgPdfCfg -Name "SheetPdfMaxSizeMB" -Default "50")
$grpImgPdf.Controls.Add($txtSheetPdfMaxMB)

# --- 従来モード（切り抜き画像のみPDF）用オプション ---
$lblImgPaper = New-Object System.Windows.Forms.Label
$lblImgPaper.Text = "用紙:"
$lblImgPaper.Location = New-Object System.Drawing.Point(12, 138)
$lblImgPaper.Size = New-Object System.Drawing.Size(40, 20)
$grpImgPdf.Controls.Add($lblImgPaper)

$cmbImgPaper = New-Object System.Windows.Forms.ComboBox
$cmbImgPaper.DropDownStyle = "DropDownList"
$cmbImgPaper.Location = New-Object System.Drawing.Point(52, 135)
$cmbImgPaper.Size = New-Object System.Drawing.Size(60, 22)
foreach ($pp in @("A4", "A3", "A2", "A1", "A0")) { [void]$cmbImgPaper.Items.Add($pp) }
$imgPaperSaved = [string](Get-ImgPdfCfg -Name "ImgPdfPaper" -Default "A2")
$cmbImgPaper.SelectedItem = if ($cmbImgPaper.Items.Contains($imgPaperSaved)) { $imgPaperSaved } else { "A2" }
$grpImgPdf.Controls.Add($cmbImgPaper)

$lblImgOrient = New-Object System.Windows.Forms.Label
$lblImgOrient.Text = "向き:"
$lblImgOrient.Location = New-Object System.Drawing.Point(122, 138)
$lblImgOrient.Size = New-Object System.Drawing.Size(40, 20)
$grpImgPdf.Controls.Add($lblImgOrient)

$cmbImgOrient = New-Object System.Windows.Forms.ComboBox
$cmbImgOrient.DropDownStyle = "DropDownList"
$cmbImgOrient.Location = New-Object System.Drawing.Point(162, 135)
$cmbImgOrient.Size = New-Object System.Drawing.Size(60, 22)
[void]$cmbImgOrient.Items.Add("横")
[void]$cmbImgOrient.Items.Add("縦")
$imgOrientSaved = [string](Get-ImgPdfCfg -Name "ImgPdfOrientation" -Default "横")
$cmbImgOrient.SelectedItem = if ($cmbImgOrient.Items.Contains($imgOrientSaved)) { $imgOrientSaved } else { "横" }
$grpImgPdf.Controls.Add($cmbImgOrient)

$lblImgCols = New-Object System.Windows.Forms.Label
$lblImgCols.Text = "列:"
$lblImgCols.Location = New-Object System.Drawing.Point(232, 138)
$lblImgCols.Size = New-Object System.Drawing.Size(28, 20)
$grpImgPdf.Controls.Add($lblImgCols)

$txtImgCols = New-Object System.Windows.Forms.TextBox
$txtImgCols.Location = New-Object System.Drawing.Point(260, 135)
$txtImgCols.Size = New-Object System.Drawing.Size(40, 22)
$txtImgCols.Text = [string](Get-ImgPdfCfg -Name "ImgPdfCols" -Default "2")
$grpImgPdf.Controls.Add($txtImgCols)

$lblImgRows = New-Object System.Windows.Forms.Label
$lblImgRows.Text = "行:"
$lblImgRows.Location = New-Object System.Drawing.Point(310, 138)
$lblImgRows.Size = New-Object System.Drawing.Size(28, 20)
$grpImgPdf.Controls.Add($lblImgRows)

$txtImgRows = New-Object System.Windows.Forms.TextBox
$txtImgRows.Location = New-Object System.Drawing.Point(338, 135)
$txtImgRows.Size = New-Object System.Drawing.Size(40, 22)
$txtImgRows.Text = [string](Get-ImgPdfCfg -Name "ImgPdfRows" -Default "2")
$grpImgPdf.Controls.Add($txtImgRows)

$lblImgQ = New-Object System.Windows.Forms.Label
$lblImgQ.Text = "JPEG品質:"
$lblImgQ.Location = New-Object System.Drawing.Point(388, 138)
$lblImgQ.Size = New-Object System.Drawing.Size(70, 20)
$grpImgPdf.Controls.Add($lblImgQ)

$txtImgQ = New-Object System.Windows.Forms.TextBox
$txtImgQ.Location = New-Object System.Drawing.Point(458, 135)
$txtImgQ.Size = New-Object System.Drawing.Size(45, 22)
$txtImgQ.Text = [string](Get-ImgPdfCfg -Name "ImgPdfJpegQuality" -Default "80")
$grpImgPdf.Controls.Add($txtImgQ)

$lblImgMaxW = New-Object System.Windows.Forms.Label
$lblImgMaxW.Text = "最大幅px (0=元のまま):"
$lblImgMaxW.Location = New-Object System.Drawing.Point(12, 168)
$lblImgMaxW.Size = New-Object System.Drawing.Size(135, 20)
$grpImgPdf.Controls.Add($lblImgMaxW)

$txtImgMaxW = New-Object System.Windows.Forms.TextBox
$txtImgMaxW.Location = New-Object System.Drawing.Point(148, 165)
$txtImgMaxW.Size = New-Object System.Drawing.Size(55, 22)
$txtImgMaxW.Text = [string](Get-ImgPdfCfg -Name "ImgPdfMaxWidthPx" -Default "0")
$grpImgPdf.Controls.Add($txtImgMaxW)

$lblImgMaxPages = New-Object System.Windows.Forms.Label
$lblImgMaxPages.Text = "最大ページ (0=無制限):"
$lblImgMaxPages.Location = New-Object System.Drawing.Point(212, 168)
$lblImgMaxPages.Size = New-Object System.Drawing.Size(130, 20)
$grpImgPdf.Controls.Add($lblImgMaxPages)

$txtImgMaxPages = New-Object System.Windows.Forms.TextBox
$txtImgMaxPages.Location = New-Object System.Drawing.Point(342, 165)
$txtImgMaxPages.Size = New-Object System.Drawing.Size(50, 22)
$txtImgMaxPages.Text = [string](Get-ImgPdfCfg -Name "ImgPdfMaxPages" -Default "50")
$grpImgPdf.Controls.Add($txtImgMaxPages)

$lblImgMaxMB = New-Object System.Windows.Forms.Label
$lblImgMaxMB.Text = "最大MB (0=無制限):"
$lblImgMaxMB.Location = New-Object System.Drawing.Point(394, 168)
$lblImgMaxMB.Size = New-Object System.Drawing.Size(106, 20)
$grpImgPdf.Controls.Add($lblImgMaxMB)

$txtImgMaxMB = New-Object System.Windows.Forms.TextBox
$txtImgMaxMB.Location = New-Object System.Drawing.Point(502, 165)
$txtImgMaxMB.Size = New-Object System.Drawing.Size(38, 22)
$txtImgMaxMB.Text = [string](Get-ImgPdfCfg -Name "ImgPdfMaxSizeMB" -Default "150")
$grpImgPdf.Controls.Add($txtImgMaxMB)

$lblPdfModeHint = New-Object System.Windows.Forms.Label
$lblPdfModeHint.Text = "※ 既定は有効シート全体をベクター保持＋画像軽量化してPDF出力・自動分割します"
$lblPdfModeHint.ForeColor = [System.Drawing.Color]::DimGray
$lblPdfModeHint.Location = New-Object System.Drawing.Point(12, 195)
$lblPdfModeHint.Size = New-Object System.Drawing.Size(522, 18)
$grpImgPdf.Controls.Add($lblPdfModeHint)

$updatePdfUiState = {
    $on = $chkImgPdf.Checked
    $isSheet = ($cmbPdfMode.SelectedIndex -eq 0)
    $cmbPdfMode.Enabled = $on
    foreach ($c in @($chkSheetPdfOnlyVisual, $chkSheetPdfFitWidth, $chkSheetPdfIncludeHidden, $lblSheetPdfQ, $txtSheetPdfQ, $lblSheetPdfMaxW, $txtSheetPdfMaxW, $lblSheetPdfMaxPages, $txtSheetPdfMaxPages, $lblSheetPdfMaxMB, $txtSheetPdfMaxMB)) {
        $c.Enabled = ($on -and $isSheet)
    }
    foreach ($c in @($lblImgPaper, $cmbImgPaper, $lblImgOrient, $cmbImgOrient, $lblImgCols, $txtImgCols, $lblImgRows, $txtImgRows, $lblImgQ, $txtImgQ, $lblImgMaxW, $txtImgMaxW, $lblImgMaxPages, $txtImgMaxPages, $lblImgMaxMB, $txtImgMaxMB)) {
        $c.Enabled = ($on -and (-not $isSheet))
    }
}
$chkImgPdf.Add_CheckedChanged($updatePdfUiState)
$cmbPdfMode.Add_SelectedIndexChanged($updatePdfUiState)
& $updatePdfUiState

$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Text = "待機中"
if ($script:ConfigLoadWarning) { $lblStatus.Text = $script:ConfigLoadWarning }
$lblStatus.Location = New-Object System.Drawing.Point(15, 477)
$lblStatus.Size = New-Object System.Drawing.Size(530, 20)
$form.Controls.Add($lblStatus)

$btnRun = New-Object System.Windows.Forms.Button
$btnRun.Text = "CSV化・分割保存を実行"
$btnRun.Location = New-Object System.Drawing.Point(175, 508)
$btnRun.Size = New-Object System.Drawing.Size(210, 36)
$btnRun.Add_Click({
    $src = $txtSrc.Text.Trim()
    $out = $txtOut.Text.Trim()
    $prefix = $txtPrefix.Text.Trim()
    $incSub = $chkIncludeSubFolder.Checked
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
    $imgColsText = $txtImgCols.Text.Trim()
    $imgColsVal = 0
    if (-not [int]::TryParse($imgColsText, [ref]$imgColsVal) -or $imgColsVal -lt 1 -or $imgColsVal -gt 10) {
        [System.Windows.Forms.MessageBox]::Show("埋め込み画像PDFの列は 1～10 の整数で入力してください。" + [Environment]::NewLine + "入力値: $imgColsText", "エラー") | Out-Null
        return
    }
    $imgRowsText = $txtImgRows.Text.Trim()
    $imgRowsVal = 0
    if (-not [int]::TryParse($imgRowsText, [ref]$imgRowsVal) -or $imgRowsVal -lt 1 -or $imgRowsVal -gt 10) {
        [System.Windows.Forms.MessageBox]::Show("埋め込み画像PDFの行は 1～10 の整数で入力してください。" + [Environment]::NewLine + "入力値: $imgRowsText", "エラー") | Out-Null
        return
    }
    $imgQText = $txtImgQ.Text.Trim()
    $imgQVal = 0
    if (-not [int]::TryParse($imgQText, [ref]$imgQVal) -or $imgQVal -lt 1 -or $imgQVal -gt 100) {
        [System.Windows.Forms.MessageBox]::Show("埋め込み画像PDFのJPEG品質は 1～100 の整数で入力してください。" + [Environment]::NewLine + "入力値: $imgQText", "エラー") | Out-Null
        return
    }
    $imgMaxWText = $txtImgMaxW.Text.Trim()
    $imgMaxWVal = 0
    if (-not [int]::TryParse($imgMaxWText, [ref]$imgMaxWVal) -or $imgMaxWVal -lt 0) {
        [System.Windows.Forms.MessageBox]::Show("埋め込み画像PDFの最大幅pxは 0 以上の整数で入力してください（0 = 元の解像度のまま）。" + [Environment]::NewLine + "入力値: $imgMaxWText", "エラー") | Out-Null
        return
    }
    $imgMaxPagesText = $txtImgMaxPages.Text.Trim()
    $imgMaxPagesVal = 0
    if (-not [int]::TryParse($imgMaxPagesText, [ref]$imgMaxPagesVal) -or $imgMaxPagesVal -lt 0) {
        [System.Windows.Forms.MessageBox]::Show("埋め込み画像PDFの最大ページは 0 以上の整数で入力してください（0 = 無制限）。" + [Environment]::NewLine + "入力値: $imgMaxPagesText", "エラー") | Out-Null
        return
    }
    $imgMaxMBText = $txtImgMaxMB.Text.Trim()
    $imgMaxMBVal = 0
    if (-not [int]::TryParse($imgMaxMBText, [ref]$imgMaxMBVal) -or $imgMaxMBVal -lt 0) {
        [System.Windows.Forms.MessageBox]::Show("埋め込み画像PDFの最大MBは 0 以上の整数で入力してください（0 = 無制限）。" + [Environment]::NewLine + "入力値: $imgMaxMBText", "エラー") | Out-Null
        return
    }
    try {
        $btnRun.Enabled = $false
    $selectedPdfMode = if ($cmbPdfMode.SelectedIndex -eq 1) { "Image" } else { "Sheet" }
    $sheetQText = $txtSheetPdfQ.Text.Trim()
    $sheetQVal = 80
    if (-not [int]::TryParse($sheetQText, [ref]$sheetQVal) -or $sheetQVal -lt 30 -or $sheetQVal -gt 98) {
        [System.Windows.Forms.MessageBox]::Show("シートPDFの画像JPEG品質は 30～98 の整数で入力してください。" + [Environment]::NewLine + "入力値: $sheetQText", "エラー") | Out-Null
        return
    }
    $sheetMaxWText = $txtSheetPdfMaxW.Text.Trim()
    $sheetMaxWVal = 1600
    if (-not [int]::TryParse($sheetMaxWText, [ref]$sheetMaxWVal) -or $sheetMaxWVal -lt 0) {
        [System.Windows.Forms.MessageBox]::Show("シートPDFの最大画像幅pxは 0 以上の整数で入力してください（0 = 原寸）。" + [Environment]::NewLine + "入力値: $sheetMaxWText", "エラー") | Out-Null
        return
    }
    $sheetMaxPagesText = $txtSheetPdfMaxPages.Text.Trim()
    $sheetMaxPagesVal = 100
    if (-not [int]::TryParse($sheetMaxPagesText, [ref]$sheetMaxPagesVal) -or $sheetMaxPagesVal -lt 0) {
        [System.Windows.Forms.MessageBox]::Show("シートPDFの最大ページは 0 以上の整数で入力してください（0 = 無制限）。" + [Environment]::NewLine + "入力値: $sheetMaxPagesText", "エラー") | Out-Null
        return
    }
    $sheetMaxMBText = $txtSheetPdfMaxMB.Text.Trim()
    $sheetMaxMBVal = 50.0
    if (-not [double]::TryParse($sheetMaxMBText, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$sheetMaxMBVal) -or $sheetMaxMBVal -lt 0) {
        [System.Windows.Forms.MessageBox]::Show("シートPDFの最大MBは 0 以上の数値で入力してください（0 = 無制限）。" + [Environment]::NewLine + "入力値: $sheetMaxMBText", "エラー") | Out-Null
        return
    }
    $sheetPdfOpt = New-Object ExcelSheetPdfOptions
    $sheetPdfOpt.MaxPages = [int]$sheetMaxPagesVal
    $sheetPdfOpt.MaxSizeMB = [double]$sheetMaxMBVal
    $sheetPdfOpt.JpegQuality = [int]$sheetQVal
    $sheetPdfOpt.MaxImageWidthPx = [int]$sheetMaxWVal
    $sheetPdfOpt.OptimizeImages = $true
    $sheetPdfOpt.FitToOnePageWide = $chkSheetPdfFitWidth.Checked
    $sheetPdfOpt.IncludeHiddenSheets = $chkSheetPdfIncludeHidden.Checked
    $sheetPdfOpt.OnlyVisualSheets = $chkSheetPdfOnlyVisual.Checked
    $sheetPdfOpt.DropBlankPages = $true
        Save-Config -SrcDir $src -OutDir $out -Prefix $prefix -IncludeSubFolder $incSub -TargetCount $txtCount.Text.Trim() -SkipHiddenSheet $chkSkipHiddenSheet.Checked -SkipHiddenRow $chkSkipHiddenRow.Checked -IncludeXlsm $chkIncludeXlsm.Checked -ExportImagesToPdf $chkImgPdf.Checked -ImgPdfPaper ([string]$cmbImgPaper.SelectedItem) -ImgPdfOrientation ([string]$cmbImgOrient.SelectedItem) -ImgPdfCols $imgColsText -ImgPdfRows $imgRowsText -ImgPdfJpegQuality $imgQText -ImgPdfMaxWidthPx $imgMaxWText -ImgPdfMaxPages $imgMaxPagesText -ImgPdfMaxSizeMB $imgMaxMBText -PdfMode $selectedPdfMode -SheetPdfOnlyVisual $chkSheetPdfOnlyVisual.Checked -SheetPdfFitWidth $chkSheetPdfFitWidth.Checked -SheetPdfIncludeHidden $chkSheetPdfIncludeHidden.Checked -SheetPdfJpegQuality $sheetQText -SheetPdfMaxImageWidthPx $sheetMaxWText -SheetPdfMaxPages $sheetMaxPagesText -SheetPdfMaxSizeMB $sheetMaxMBText
        $targetCount = $parsedCount
                $imgPdfOpt = New-Object ExcelImgPdfOptions
        $imgPdfOpt.PaperSize = [string]$cmbImgPaper.SelectedItem
        $imgPdfOpt.Orientation = [string]$cmbImgOrient.SelectedItem
        $imgPdfOpt.Cols = [int]$imgColsVal
        $imgPdfOpt.Rows = [int]$imgRowsVal
        $imgPdfOpt.JpegQuality = [int]$imgQVal
        $imgPdfOpt.MaxWidthPx = [int]$imgMaxWVal
        $imgPdfOpt.MaxPages = [int]$imgMaxPagesVal
        $imgPdfOpt.MaxSizeMB = [double]$imgMaxMBVal
        Invoke-ExcelToCsv -SrcDir $src -OutDir $out -Prefix $prefix -IncludeSubFolder $incSub -TargetCount $targetCount -SkipHiddenSheet $chkSkipHiddenSheet.Checked -SkipHiddenRow $chkSkipHiddenRow.Checked -IncludeXlsm $chkIncludeXlsm.Checked -StatusLabel $lblStatus -ExportImagesToPdf $chkImgPdf.Checked -ImgPdfOptions $imgPdfOpt -PdfMode $selectedPdfMode -SheetPdfOptions $sheetPdfOpt -Lightweight $chkLightweight.Checked
    } catch {
        $lblStatus.Text = "エラー発生"
        $errFileLine = if ($script:LastErrorFile) { "`n対象ファイル: $($script:LastErrorFile)" } else { "" }
        $errLogLine = if ($script:LastLogPath) { "`n処理ログ: $($script:LastLogPath)" } else { "" }
        [System.Windows.Forms.MessageBox]::Show("処理中にエラーが発生しました:`n$($_.Exception.Message)$errFileLine$errLogLine", "エラー") | Out-Null
    } finally {
        $btnRun.Enabled = $true
    }
})
$form.Controls.Add($btnRun)

[void]$form.ShowDialog()
