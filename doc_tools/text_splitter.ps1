param(
    [string]$InputPath = "",
    [string]$OutputDir = "",
    [ValidateSet("lines", "size", "parts")]
    [string]$SplitMode = "lines",
    [int]$LinesPerFile = 1000,
    [int]$HeaderLines = 0,
    [double]$SizeValue = 500,
    [ValidateSet("KB", "MB")]
    [string]$SizeUnit = "KB",
    [int]$PartCount = 2,
    [ValidateSet("crlf", "lf", "keep")]
    [string]$Newline = "crlf",
    [ValidateSet("utf8bom", "utf8", "keep")]
    [string]$Encoding = "utf8bom",
    [switch]$IncludeSubfolders,
    [switch]$KeepStructure,
    [string]$Extensions = ".txt;.md;.csv;.log;.sh;.ps1;.tsv;.json;.xml;.yaml;.yml",
    [switch]$Headless
)

# text_splitter.ps1
# テキストファイルを、行数・サイズ・分割数で分けて別フォルダへ保存します。
# 読み込み時に文字コードを自動判定し、出力の改行コードと文字コードを選べます。
# Windows PowerShell 5.1 で動作します。

$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

try {
    [System.Windows.Forms.Application]::EnableVisualStyles()
} catch { }
$dpiCs = @"
using System;
using System.Runtime.InteropServices;
public static class TextSplitterDpi {
    [DllImport("user32.dll")]
    public static extern bool SetProcessDPIAware();
}
"@
try {
    Add-Type -TypeDefinition $dpiCs -Language CSharp
    [void][TextSplitterDpi]::SetProcessDPIAware()
} catch { }

$folderPickerCs = @"
using System;
using System.Runtime.InteropServices;

public class ModernFolderPickerTextSplitter {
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
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

public class TextSplitLine {
    public string Text;
    public string Term;
    public TextSplitLine(string text, string term) { Text = text; Term = term; }
}

public class TextSplitDetected {
    public string Text;
    public string EncodingName;
    public string EncodingKey;
    public int CodePage;
    public bool HasBom;
    public string NewlineKind;
    public int CountCrlf;
    public int CountLf;
    public int CountCr;
    public List<TextSplitLine> Lines;
}

public class TextSplitOptions {
    public string Mode = "lines";
    public int LinesPerFile = 1000;
    public int HeaderLines = 0;
    public long SizeLimitBytes = 500L * 1024L;
    public int PartCount = 2;
    public string NewlineMode = "crlf";
    public string EncodingMode = "utf8bom";
    public bool IncludeSubfolders = false;
    public bool KeepStructure = true;
    public string Extensions = ".txt;.md;.csv;.log;.sh;.ps1;.tsv;.json;.xml;.yaml;.yml";
}

public class TextSplitFileResult {
    public string SourcePath;
    public string RelativePath;
    public string EncodingName;
    public string NewlineKind;
    public int LineCount;
    public List<string> OutputFiles = new List<string>();
    public List<string> Notes = new List<string>();
    public string Error;
    public bool Skipped;
}

public class TextSplitSummary {
    public int Files;
    public int Succeeded;
    public int Errors;
    public int Parts;
    public bool Cancelled;
    public string Message = "";
    public List<TextSplitFileResult> Results = new List<TextSplitFileResult>();
    public List<string> LogLines = new List<string>();
    public int ExitCode;
}

public static class TextSplitterEngine {
    public static volatile bool CancelRequested = false;
    public static Action<string> LogSink = null;
    public static Action<int, int, string> ProgressSink = null;
    public static Action Pump = null;

    public static void ResetCancel() { CancelRequested = false; }
    public static void RequestCancel() { CancelRequested = true; }

    private static void Log(string message) {
        if (LogSink != null) LogSink(message);
    }

    private static void Report(int done, int total, string status) {
        if (ProgressSink != null) ProgressSink(done, total, status);
        if (Pump != null) Pump();
    }

    public static string NormalizePath(string path) {
        if (string.IsNullOrWhiteSpace(path)) return "";
        string full = Path.GetFullPath(path.Trim().Trim('"'));
        if (full.Length > 3) full = full.TrimEnd('\\');
        return full;
    }

    private static bool SamePath(string a, string b) {
        return string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsInside(string child, string parent) {
        if (string.IsNullOrEmpty(child) || string.IsNullOrEmpty(parent)) return false;
        if (SamePath(child, parent)) return true;
        string prefix = parent.EndsWith("\\") ? parent : parent + "\\";
        return child.StartsWith(prefix, StringComparison.OrdinalIgnoreCase);
    }

    private static string RelativeFrom(string root, string fullPath) {
        string rootFull = NormalizePath(root);
        string target = Path.GetFullPath(fullPath);
        if (SamePath(target.TrimEnd('\\'), rootFull)) return "";
        string prefix = rootFull.EndsWith("\\") ? rootFull : rootFull + "\\";
        if (target.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) return target.Substring(prefix.Length);
        return Path.GetFileName(target);
    }

    public static HashSet<string> ParseExtensions(string filter) {
        HashSet<string> set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (string.IsNullOrWhiteSpace(filter)) return set;
        string trimmed = filter.Trim();
        if (trimmed == "*" || trimmed == "*.*") return set;
        IEnumerable<string> tokens = trimmed.Split(new char[] { ';', ',', ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries)
            .Select(t => t.Trim().TrimStart('*'))
            .Where(t => t.Length > 0)
            .Select(t => t.StartsWith(".") ? t : "." + t);
        foreach (string t in tokens) {
            if (t == ".*") { set.Clear(); return set; }
            set.Add(t);
        }
        return set;
    }

    private static bool StartsWithBytes(byte[] data, byte[] prefix) {
        if (data.Length < prefix.Length) return false;
        return prefix.Select((b, i) => data[i] == b).All(x => x);
    }

    private static bool TryStrictUtf8(byte[] data, int offset, out string text) {
        text = null;
        try {
            UTF8Encoding strict = new UTF8Encoding(false, true);
            text = strict.GetString(data, offset, data.Length - offset);
            return true;
        } catch (DecoderFallbackException) {
            return false;
        } catch (ArgumentException) {
            return false;
        }
    }

    private static bool TryDecode(byte[] data, int codePage, out string text) {
        text = null;
        try {
            Encoding enc = Encoding.GetEncoding(codePage, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback);
            text = enc.GetString(data);
            return true;
        } catch {
            return false;
        }
    }

    private static int ScoreText(string text) {
        if (text == null) return int.MinValue / 4;
        int score = 0;
        foreach (char c in text) {
            if (c == '\uFFFD') score -= 80;
            else if (c < 32 && c != '\t' && c != '\n' && c != '\r') score -= 30;
            else if (c >= 0x3040 && c <= 0x30FF) score += 4;
            else if (c >= 0x4E00 && c <= 0x9FFF) score += 3;
            else if (c >= 0xFF61 && c <= 0xFF9F) score += 2;
            else if (c >= 0xE000 && c <= 0xF8FF) score -= 10;
        }
        return score;
    }

    public static TextSplitDetected DetectAndDecode(byte[] data) {
        TextSplitDetected d = new TextSplitDetected();
        if (data == null) data = new byte[0];

        byte[] utf32le = new byte[] { 0xFF, 0xFE, 0x00, 0x00 };
        byte[] utf32be = new byte[] { 0x00, 0x00, 0xFE, 0xFF };
        byte[] utf8bom = new byte[] { 0xEF, 0xBB, 0xBF };
        byte[] utf16le = new byte[] { 0xFF, 0xFE };
        byte[] utf16be = new byte[] { 0xFE, 0xFF };

        if (StartsWithBytes(data, utf32le)) {
            d.EncodingKey = "utf32le";
            d.EncodingName = "UTF-32 LE (BOMあり)";
            d.CodePage = 12000;
            d.HasBom = true;
            d.Text = Encoding.UTF32.GetString(data, 4, data.Length - 4);
        } else if (StartsWithBytes(data, utf32be)) {
            d.EncodingKey = "utf32be";
            d.EncodingName = "UTF-32 BE (BOMあり)";
            d.CodePage = 12001;
            d.HasBom = true;
            Encoding be32 = new UTF32Encoding(true, true);
            d.Text = be32.GetString(data, 4, data.Length - 4);
        } else if (StartsWithBytes(data, utf8bom)) {
            d.EncodingKey = "utf8bom";
            d.EncodingName = "UTF-8 (BOMあり)";
            d.CodePage = 65001;
            d.HasBom = true;
            string t;
            if (TryStrictUtf8(data, 3, out t)) d.Text = t;
            else d.Text = new UTF8Encoding(false, false).GetString(data, 3, data.Length - 3);
        } else if (StartsWithBytes(data, utf16le)) {
            d.EncodingKey = "utf16le";
            d.EncodingName = "UTF-16 LE (BOMあり)";
            d.CodePage = 1200;
            d.HasBom = true;
            d.Text = Encoding.Unicode.GetString(data, 2, data.Length - 2);
        } else if (StartsWithBytes(data, utf16be)) {
            d.EncodingKey = "utf16be";
            d.EncodingName = "UTF-16 BE (BOMあり)";
            d.CodePage = 1201;
            d.HasBom = true;
            d.Text = Encoding.BigEndianUnicode.GetString(data, 2, data.Length - 2);
        } else {
            string utf8;
            if (TryStrictUtf8(data, 0, out utf8)) {
                d.EncodingKey = "utf8";
                d.EncodingName = "UTF-8 (BOMなし)";
                d.CodePage = 65001;
                d.HasBom = false;
                d.Text = utf8;
            } else {
                string euc;
                string sjis;
                bool eucOk = TryDecode(data, 51932, out euc);
                bool sjisOk = TryDecode(data, 932, out sjis);
                int eucScore = eucOk ? ScoreText(euc) : int.MinValue / 4;
                int sjisScore = sjisOk ? ScoreText(sjis) : int.MinValue / 4;
                if (eucOk && (!sjisOk || eucScore > sjisScore)) {
                    d.EncodingKey = "eucjp";
                    d.EncodingName = "EUC-JP";
                    d.CodePage = 51932;
                    d.Text = euc;
                } else if (sjisOk) {
                    d.EncodingKey = "sjis";
                    d.EncodingName = "Shift_JIS (CP932)";
                    d.CodePage = 932;
                    d.Text = sjis;
                } else {
                    d.EncodingKey = "sjis";
                    d.EncodingName = "Shift_JIS (CP932・置換あり)";
                    d.CodePage = 932;
                    d.Text = Encoding.GetEncoding(932).GetString(data);
                }
                d.HasBom = false;
            }
        }

        d.Lines = SplitLines(d.Text ?? "");
        d.CountCrlf = d.Lines.Count(l => l.Term == "\r\n");
        d.CountLf = d.Lines.Count(l => l.Term == "\n");
        d.CountCr = d.Lines.Count(l => l.Term == "\r");
        int kinds = (d.CountCrlf > 0 ? 1 : 0) + (d.CountLf > 0 ? 1 : 0) + (d.CountCr > 0 ? 1 : 0);
        if (kinds == 0) d.NewlineKind = "改行なし";
        else if (kinds > 1) d.NewlineKind = "混在";
        else if (d.CountCrlf > 0) d.NewlineKind = "CRLF";
        else if (d.CountLf > 0) d.NewlineKind = "LF";
        else d.NewlineKind = "CR";
        return d;
    }

    public static List<TextSplitLine> SplitLines(string text) {
        List<TextSplitLine> lines = new List<TextSplitLine>();
        if (string.IsNullOrEmpty(text)) return lines;
        string[] parts = Regex.Split(text, "(\r\n|\r|\n)");
        Queue<string> q = new Queue<string>(parts);
        while (q.Count > 0) {
            string content = q.Dequeue();
            if (q.Count == 0) {
                if (content.Length > 0) lines.Add(new TextSplitLine(content, ""));
                break;
            }
            string delim = q.Dequeue();
            lines.Add(new TextSplitLine(content, delim));
        }
        return lines;
    }

    private static string MajorityNewline(TextSplitDetected d) {
        int max = Math.Max(d.CountCrlf, Math.Max(d.CountLf, d.CountCr));
        if (max <= 0) return "\r\n";
        if (d.CountCrlf == max) return "\r\n";
        if (d.CountLf == max) return "\n";
        return "\r";
    }

    private static string OriginalNewline(TextSplitDetected d) {
        if (d.NewlineKind == "LF") return "\n";
        if (d.NewlineKind == "CR") return "\r";
        if (d.NewlineKind == "CRLF") return "\r\n";
        return MajorityNewline(d);
    }

    private static string ResolveNewline(TextSplitDetected d, string mode) {
        if (mode == "lf") return "\n";
        if (mode == "keep") return OriginalNewline(d);
        return "\r\n";
    }

    private static Encoding ResolveEncoding(TextSplitDetected d, string mode, out byte[] preamble) {
        if (mode == "utf8") {
            preamble = new byte[0];
            return new UTF8Encoding(false);
        }
        if (mode == "keep") {
            Encoding enc = Encoding.GetEncoding(d.CodePage);
            if (d.EncodingKey == "utf32be") enc = new UTF32Encoding(true, true);
            if (d.EncodingKey == "utf16be") enc = new UnicodeEncoding(true, true);
            if (d.HasBom) preamble = enc.GetPreamble();
            else preamble = new byte[0];
            if (d.EncodingKey == "utf8" || d.EncodingKey == "utf8bom") {
                enc = new UTF8Encoding(d.HasBom);
                preamble = d.HasBom ? enc.GetPreamble() : new byte[0];
            }
            return enc;
        }
        UTF8Encoding bom = new UTF8Encoding(true);
        preamble = bom.GetPreamble();
        return bom;
    }

    private static int LineBytes(TextSplitLine line, Encoding enc, string newline) {
        int n = enc.GetByteCount(line.Text ?? "");
        if (!string.IsNullOrEmpty(line.Term)) n += enc.GetByteCount(newline);
        return n;
    }

    private static byte[] RenderPart(IEnumerable<TextSplitLine> lines, Encoding enc, byte[] preamble, string newline) {
        List<byte> buf = new List<byte>();
        if (preamble != null && preamble.Length > 0) buf.AddRange(preamble);
        foreach (TextSplitLine line in lines) {
            buf.AddRange(enc.GetBytes(line.Text ?? ""));
            if (!string.IsNullOrEmpty(line.Term)) buf.AddRange(enc.GetBytes(newline));
        }
        return buf.ToArray();
    }

    private static List<List<TextSplitLine>> ChunkByCount(List<TextSplitLine> body, int size) {
        List<List<TextSplitLine>> chunks = new List<List<TextSplitLine>>();
        if (body.Count == 0) {
            chunks.Add(new List<TextSplitLine>());
            return chunks;
        }
        int count = (body.Count + size - 1) / size;
        foreach (int idx in Enumerable.Range(0, count)) {
            chunks.Add(body.Skip(idx * size).Take(size).ToList());
        }
        return chunks;
    }

    private static List<List<TextSplitLine>> ChunkByParts(List<TextSplitLine> body, int parts, List<string> notes) {
        List<List<TextSplitLine>> chunks = new List<List<TextSplitLine>>();
        if (body.Count == 0) {
            chunks.Add(new List<TextSplitLine>());
            return chunks;
        }
        int use = parts;
        if (use > body.Count) {
            notes.Add("分割数 " + parts + " が本文の行数 " + body.Count + " より多いため、" + body.Count + " 個にしました。");
            use = body.Count;
        }
        int baseSize = body.Count / use;
        int extra = body.Count % use;
        int offset = 0;
        foreach (int idx in Enumerable.Range(0, use)) {
            int take = baseSize + (idx < extra ? 1 : 0);
            chunks.Add(body.Skip(offset).Take(take).ToList());
            offset += take;
        }
        return chunks;
    }

    private static List<List<TextSplitLine>> ChunkBySize(List<TextSplitLine> body, List<TextSplitLine> header, Encoding enc, byte[] preamble, string newline, long limit, List<string> notes) {
        List<List<TextSplitLine>> chunks = new List<List<TextSplitLine>>();
        long bomLen = preamble == null ? 0 : preamble.Length;
        long headerBytes = header.Select(h => (long)LineBytes(h, enc, newline)).Sum();
        if (body.Count == 0) {
            chunks.Add(new List<TextSplitLine>());
            return chunks;
        }
        List<TextSplitLine> current = new List<TextSplitLine>();
        long currentBytes = bomLen + headerBytes;
        foreach (TextSplitLine line in body) {
            long lb = LineBytes(line, enc, newline);
            if (current.Count > 0 && currentBytes + lb > limit) {
                chunks.Add(current);
                current = new List<TextSplitLine>();
                currentBytes = bomLen + headerBytes;
            }
            if (current.Count == 0 && bomLen + headerBytes + lb > limit) {
                notes.Add("1行が上限 " + limit + " バイトを超えるため、その行だけを単独で出力しました。");
            }
            current.Add(line);
            currentBytes += lb;
        }
        if (current.Count > 0) chunks.Add(current);
        return chunks;
    }

    private static string PartName(string sourcePath, int index, int total) {
        string baseName = Path.GetFileNameWithoutExtension(sourcePath);
        string ext = Path.GetExtension(sourcePath);
        int digits = Math.Max(3, total.ToString().Length);
        return baseName + "_part" + index.ToString(new string('0', digits)) + ext;
    }

    public static TextSplitFileResult SplitOneFile(string sourcePath, string destDir, string relativePath, TextSplitOptions opt) {
        TextSplitFileResult result = new TextSplitFileResult();
        result.SourcePath = sourcePath;
        result.RelativePath = relativePath;
        try {
            byte[] data = File.ReadAllBytes(sourcePath);
            TextSplitDetected det = DetectAndDecode(data);
            result.EncodingName = det.EncodingName;
            result.NewlineKind = det.NewlineKind;
            result.LineCount = det.Lines.Count;
            Log("FILE  " + relativePath);
            Log("  検出文字コード: " + det.EncodingName);
            Log("  検出改行コード: " + det.NewlineKind + "  (CRLF " + det.CountCrlf + " / LF " + det.CountLf + " / CR " + det.CountCr + ")");

            int headerCount = opt.HeaderLines;
            if (headerCount < 0) headerCount = 0;
            if (headerCount > det.Lines.Count) headerCount = det.Lines.Count;
            List<TextSplitLine> header = det.Lines.Take(headerCount).ToList();
            List<TextSplitLine> body = det.Lines.Skip(headerCount).ToList();

            string newline = ResolveNewline(det, opt.NewlineMode);
            byte[] preamble;
            Encoding enc = ResolveEncoding(det, opt.EncodingMode, out preamble);

            List<List<TextSplitLine>> chunks;
            string mode = (opt.Mode ?? "lines").ToLowerInvariant();
            if (mode == "size") {
                chunks = ChunkBySize(body, header, enc, preamble, newline, opt.SizeLimitBytes, result.Notes);
            } else if (mode == "parts") {
                chunks = ChunkByParts(body, opt.PartCount, result.Notes);
            } else {
                int per = opt.LinesPerFile < 1 ? 1 : opt.LinesPerFile;
                chunks = ChunkByCount(body, per);
            }

            if (!Directory.Exists(destDir)) Directory.CreateDirectory(destDir);
            int total = chunks.Count;
            foreach (var pair in chunks.Select((chunk, i) => new { chunk, i })) {
                if (CancelRequested) break;
                IEnumerable<TextSplitLine> content = header.Count > 0 ? header.Concat(pair.chunk) : pair.chunk;
                byte[] bytes = RenderPart(content, enc, preamble, newline);
                string name = PartName(sourcePath, pair.i + 1, total);
                string dest = Path.Combine(destDir, name);
                File.WriteAllBytes(dest, bytes);
                result.OutputFiles.Add(dest);
                Log("  OUT   " + name + "  (" + bytes.Length + " bytes)");
            }
            foreach (string note in result.Notes) Log("  NOTE  " + note);
        } catch (Exception ex) {
            result.Error = ex.Message;
            Log("ERROR " + relativePath + "  " + ex.Message);
        }
        return result;
    }

    public static List<string> CollectInputs(string inputPath, TextSplitOptions opt, string outputDir) {
        string full = NormalizePath(inputPath);
        List<string> files = new List<string>();
        if (File.Exists(full)) {
            files.Add(full);
            return files;
        }
        if (!Directory.Exists(full)) return files;
        SearchOption so = opt.IncludeSubfolders ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly;
        HashSet<string> exts = ParseExtensions(opt.Extensions);
        string outFull = string.IsNullOrWhiteSpace(outputDir) ? "" : NormalizePath(outputDir);
        files = Directory.EnumerateFiles(full, "*", so)
            .Where(f => !Path.GetFileName(f).StartsWith("~$"))
            .Where(f => exts.Count == 0 || exts.Contains(Path.GetExtension(f)))
            .Where(f => string.IsNullOrEmpty(outFull) || SamePath(NormalizePath(full), outFull) || !IsInside(Path.GetFullPath(f), outFull))
            .OrderBy(f => f, StringComparer.OrdinalIgnoreCase)
            .ToList();
        return files;
    }

    public static string ValidateOptions(TextSplitOptions opt) {
        if (opt == null) return "設定がありません。";
        string mode = (opt.Mode ?? "").ToLowerInvariant();
        if (mode != "lines" && mode != "size" && mode != "parts") return "分割方法が不正です。";
        if (mode == "lines" && opt.LinesPerFile < 1) return "1ファイルあたりの行数は 1 以上の整数で指定してください。";
        if (opt.HeaderLines < 0) return "ヘッダー行数は 0 以上の整数で指定してください。";
        if (mode == "size" && opt.SizeLimitBytes < 1) return "分割サイズは 1 以上で指定してください。";
        if (mode == "parts" && opt.PartCount < 1) return "分割数は 1 以上の整数で指定してください。";
        string nl = (opt.NewlineMode ?? "").ToLowerInvariant();
        if (nl != "crlf" && nl != "lf" && nl != "keep") return "出力の改行コードが不正です。";
        string enc = (opt.EncodingMode ?? "").ToLowerInvariant();
        if (enc != "utf8bom" && enc != "utf8" && enc != "keep") return "出力の文字コードが不正です。";
        return "";
    }

    public static TextSplitSummary Run(string inputPath, string outputDir, TextSplitOptions opt) {
        TextSplitSummary sum = new TextSplitSummary();
        string bad = ValidateOptions(opt);
        if (!string.IsNullOrEmpty(bad)) {
            sum.Errors = 1;
            sum.Message = bad;
            sum.ExitCode = 1;
            Log("ERROR " + bad);
            return sum;
        }
        if (string.IsNullOrWhiteSpace(inputPath) || (!File.Exists(inputPath.Trim().Trim('"')) && !Directory.Exists(inputPath.Trim().Trim('"')))) {
            sum.Errors = 1;
            sum.Message = "入力ファイルまたはフォルダが見つかりません: " + inputPath;
            sum.ExitCode = 1;
            Log("ERROR " + sum.Message);
            return sum;
        }
        if (string.IsNullOrWhiteSpace(outputDir)) {
            sum.Errors = 1;
            sum.Message = "出力フォルダを指定してください。";
            sum.ExitCode = 1;
            Log("ERROR " + sum.Message);
            return sum;
        }

        string inputFull = NormalizePath(inputPath);
        string outputFull = NormalizePath(outputDir);
        if (File.Exists(outputFull)) {
            sum.Errors = 1;
            sum.Message = "出力先に同じ名前のファイルがあります。フォルダを指定してください: " + outputFull;
            sum.ExitCode = 1;
            Log("ERROR " + sum.Message);
            return sum;
        }
        if (!Directory.Exists(outputFull)) Directory.CreateDirectory(outputFull);

        bool inputIsFile = File.Exists(inputFull);
        string root = inputIsFile ? Path.GetDirectoryName(inputFull) : inputFull;
        List<string> files = CollectInputs(inputFull, opt, outputFull);
        sum.Files = files.Count;
        if (files.Count == 0) {
            sum.Message = "対象ファイルがありません。";
            sum.ExitCode = 0;
            Log(sum.Message);
            return sum;
        }

        HashSet<string> usedFlat = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int done = 0;
        foreach (string file in files) {
            if (CancelRequested) {
                sum.Cancelled = true;
                break;
            }
            string rel = inputIsFile ? Path.GetFileName(file) : RelativeFrom(root, file);
            string destDir = outputFull;
            if (!inputIsFile && opt.KeepStructure) {
                string relDir = Path.GetDirectoryName(rel);
                if (!string.IsNullOrEmpty(relDir)) destDir = Path.Combine(outputFull, relDir);
            } else if (!inputIsFile && !opt.KeepStructure) {
                string key = Path.GetFileName(file);
                if (usedFlat.Contains(key)) {
                    string parent = Path.GetFileName(Path.GetDirectoryName(file));
                    string stem = Path.GetFileNameWithoutExtension(file);
                    string ext = Path.GetExtension(file);
                    key = stem + "_" + parent + ext;
                    int n = 2;
                    while (usedFlat.Contains(key)) {
                        key = stem + "_" + parent + "_" + n.ToString() + ext;
                        n++;
                    }
                    destDir = outputFull;
                    // rename by copying? We split using source name. Handle collision by subfolder-like prefix via temp rename not possible.
                    // Use a dedicated folder per colliding file is worse. We'll write then rename parts.
                    TextSplitFileResult collided = SplitOneFile(file, destDir, rel, opt);
                    RenameCollidingParts(collided, file, key);
                    sum.Results.Add(collided);
                    usedFlat.Add(key);
                    if (!string.IsNullOrEmpty(collided.Error)) sum.Errors++;
                    else { sum.Succeeded++; sum.Parts += collided.OutputFiles.Count; }
                    done++;
                    Report(done, files.Count, "処理中 " + done + "/" + files.Count);
                    continue;
                }
                usedFlat.Add(key);
            }

            TextSplitFileResult one = SplitOneFile(file, destDir, rel, opt);
            sum.Results.Add(one);
            if (!string.IsNullOrEmpty(one.Error)) sum.Errors++;
            else { sum.Succeeded++; sum.Parts += one.OutputFiles.Count; }
            done++;
            Report(done, files.Count, "処理中 " + done + "/" + files.Count + "  成功 " + sum.Succeeded + "  エラー " + sum.Errors);
        }

        if (sum.Cancelled) {
            sum.Message = "中止しました。";
            sum.ExitCode = 1;
        } else if (sum.Errors > 0) {
            sum.Message = "エラーがありました。";
            sum.ExitCode = 1;
        } else {
            sum.Message = "完了しました。";
            sum.ExitCode = 0;
        }
        Log(sum.Message + "  ファイル " + sum.Succeeded + " / 出力 " + sum.Parts + " / エラー " + sum.Errors);
        return sum;
    }

    private static void RenameCollidingParts(TextSplitFileResult result, string sourcePath, string uniqueFileName) {
        if (result.OutputFiles.Count == 0) return;
        string uniqueBase = Path.GetFileNameWithoutExtension(uniqueFileName);
        string sourceBase = Path.GetFileNameWithoutExtension(sourcePath);
        List<string> renamed = new List<string>();
        foreach (string path in result.OutputFiles) {
            string name = Path.GetFileName(path);
            string newName = uniqueBase + name.Substring(sourceBase.Length);
            string dest = Path.Combine(Path.GetDirectoryName(path), newName);
            if (!SamePath(path, dest)) {
                if (File.Exists(dest)) File.Delete(dest);
                File.Move(path, dest);
            }
            renamed.Add(dest);
        }
        result.OutputFiles = renamed;
    }
}
"@
if (-not ("TextSplitterEngine" -as [type])) {
    Add-Type -TypeDefinition $engineCs -Language CSharp -ReferencedAssemblies @("System.Core")
}

$script:CancelRequested = $false
$script:UiPump = $null
$script:UiLog = $null
$script:UiProgress = $null
$script:UiStatus = $null
$script:LastSummary = $null

$scriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$configPath = Join-Path $scriptDir "text_splitter.config.json"
$script:ConfigLoadWarning = $null

function Load-TextSplitterConfig {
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

function Save-TextSplitterConfig {
    param([hashtable]$Values)
    $obj = [PSCustomObject]$Values
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    $json = $obj | ConvertTo-Json -Depth 2
    [System.IO.File]::WriteAllText($configPath, $json, $utf8NoBom)
}

function Get-CfgValue {
    param($Cfg, [string]$Name, $Default)
    if ($null -ne $Cfg -and $null -ne $Cfg.PSObject.Properties[$Name] -and $null -ne $Cfg.$Name) {
        return $Cfg.$Name
    }
    return $Default
}

function Get-SuggestedOutputDir {
    param([string]$InputPath)
    if ([string]::IsNullOrWhiteSpace($InputPath)) { return "" }
    try {
        $full = [TextSplitterEngine]::NormalizePath($InputPath)
        if (Test-Path -LiteralPath $full -PathType Leaf) {
            $parent = [System.IO.Path]::GetDirectoryName($full)
            $name = [System.IO.Path]::GetFileNameWithoutExtension($full)
            if ([string]::IsNullOrEmpty($parent)) { return ($full + "_split") }
            return (Join-Path $parent ($name + "_split"))
        }
        $parent = [System.IO.Path]::GetDirectoryName($full)
        $name = [System.IO.Path]::GetFileName($full)
        if ([string]::IsNullOrEmpty($parent) -or [string]::IsNullOrEmpty($name)) { return ($full + "_split") }
        return (Join-Path $parent ($name + "_split"))
    } catch {
        return ""
    }
}

function Write-SplitLogLine {
    param([string]$Message)
    if ($null -ne $script:UiLog) {
        $script:UiLog.AppendText($Message + [Environment]::NewLine)
        $script:UiLog.SelectionStart = $script:UiLog.Text.Length
        $script:UiLog.ScrollToCaret()
    }
    if ($Headless) {
        Write-Host $Message
    }
}

function Update-SplitProgress {
    param([int]$Done, [int]$Total, [string]$Status)
    if ($null -ne $script:UiProgress) {
        if ($Total -le 0) {
            $script:UiProgress.Value = 0
        } else {
            $pct = [int][Math]::Floor(100.0 * $Done / $Total)
            if ($pct -lt 0) { $pct = 0 }
            if ($pct -gt 100) { $pct = 100 }
            $script:UiProgress.Value = $pct
        }
    }
    if ($null -ne $script:UiStatus -and -not [string]::IsNullOrEmpty($Status)) {
        $script:UiStatus.Text = $Status
    }
    if ($null -ne $script:UiPump) {
        & $script:UiPump
    }
    if ([TextSplitterEngine]::CancelRequested -or $script:CancelRequested) {
        [TextSplitterEngine]::CancelRequested = $true
    }
}

function ConvertTo-SizeLimitBytes {
    param([double]$Value, [string]$Unit)
    if ($Unit -eq "MB") { return [long][Math]::Round($Value * 1024.0 * 1024.0) }
    return [long][Math]::Round($Value * 1024.0)
}

function New-SplitOptions {
    param(
        [string]$Mode,
        [int]$Lines,
        [int]$Header,
        [double]$Size,
        [string]$Unit,
        [int]$Parts,
        [string]$NewlineMode,
        [string]$EncodingMode,
        [bool]$Subfolders,
        [bool]$Structure,
        [string]$Ext
    )
    $opt = New-Object TextSplitOptions
    $opt.Mode = $Mode
    $opt.LinesPerFile = $Lines
    $opt.HeaderLines = $Header
    $opt.SizeLimitBytes = ConvertTo-SizeLimitBytes -Value $Size -Unit $Unit
    $opt.PartCount = $Parts
    $opt.NewlineMode = $NewlineMode
    $opt.EncodingMode = $EncodingMode
    $opt.IncludeSubfolders = $Subfolders
    $opt.KeepStructure = $Structure
    $opt.Extensions = $Ext
    return $opt
}

function Invoke-TextSplit {
    param(
        [string]$InPath,
        [string]$OutDir,
        $Options
    )
    [TextSplitterEngine]::LogSink = [Action[string]] { param($m) Write-SplitLogLine $m }
    [TextSplitterEngine]::ProgressSink = [Action[int, int, string]] { param($d, $t, $s) Update-SplitProgress -Done $d -Total $t -Status $s }
    if ($null -ne $script:UiPump) {
        [TextSplitterEngine]::Pump = [Action] { & $script:UiPump }
    } else {
        [TextSplitterEngine]::Pump = $null
    }
    try {
        $sum = [TextSplitterEngine]::Run($InPath, $OutDir, $Options)
        $script:LastSummary = $sum
        return $sum
    } finally {
        [TextSplitterEngine]::LogSink = $null
        [TextSplitterEngine]::ProgressSink = $null
        [TextSplitterEngine]::Pump = $null
    }
}

function Write-SplitSummary {
    param($Summary, [string]$InPath, [string]$OutDir)
    Write-Output "===== text_splitter 結果 ====="
    Write-Output ("入力: {0}" -f $InPath)
    Write-Output ("出力フォルダ: {0}" -f $OutDir)
    Write-Output ("対象ファイル: {0}" -f $Summary.Files)
    Write-Output ("成功: {0}" -f $Summary.Succeeded)
    Write-Output ("出力ファイル: {0}" -f $Summary.Parts)
    Write-Output ("エラー: {0}" -f $Summary.Errors)
    Write-Output ("中止: {0}" -f $Summary.Cancelled)
    Write-Output ("メッセージ: {0}" -f $Summary.Message)
    Write-Output ("終了コード: {0}" -f $Summary.ExitCode)
}

function New-SplitLabel {
    param([string]$Text, [int]$X, [int]$Y, [int]$W, [int]$H = 22)
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $Text
    $l.Location = New-Object System.Drawing.Point($X, $Y)
    $l.Size = New-Object System.Drawing.Size($W, $H)
    $l.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    return $l
}

function New-SplitButton {
    param([string]$Text, [int]$X, [int]$Y, [int]$W, [int]$H = 28)
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text
    $b.Location = New-Object System.Drawing.Point($X, $Y)
    $b.Size = New-Object System.Drawing.Size($W, $H)
    return $b
}

function Get-NewlineModeFromLabel {
    param([string]$Label)
    if ($Label -like "LF*") { return "lf" }
    if ($Label -like "元のまま*") { return "keep" }
    return "crlf"
}

function Get-EncodingModeFromLabel {
    param([string]$Label)
    if ($Label -like "*BOMなし*") { return "utf8" }
    if ($Label -like "元のまま*") { return "keep" }
    return "utf8bom"
}

function Set-ComboByMode {
    param($Combo, [string]$Mode, [string]$Kind)
    if ($Kind -eq "newline") {
        if ($Mode -eq "lf") { $Combo.SelectedIndex = 1 }
        elseif ($Mode -eq "keep") { $Combo.SelectedIndex = 2 }
        else { $Combo.SelectedIndex = 0 }
    } else {
        if ($Mode -eq "utf8") { $Combo.SelectedIndex = 1 }
        elseif ($Mode -eq "keep") { $Combo.SelectedIndex = 2 }
        else { $Combo.SelectedIndex = 0 }
    }
}


function New-TextSplitterForm {
    $cfg = Load-TextSplitterConfig

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "テキスト分割（文字コード自動判定・改行コード選択）"
    $form.Font = New-Object System.Drawing.Font("Yu Gothic UI", 9)
    $form.StartPosition = "CenterScreen"
    $form.FormBorderStyle = "FixedDialog"
    $form.MaximizeBox = $false
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::None
    $form.ClientSize = New-Object System.Drawing.Size(760, 740)
    $form.AllowDrop = $true

    $form.Controls.Add((New-SplitLabel -Text "入力 (ファイル/フォルダ):" -X 16 -Y 16 -W 150))
    $txtIn = New-Object System.Windows.Forms.TextBox
    $txtIn.Name = "txtIn"
    $txtIn.Location = New-Object System.Drawing.Point(170, 16)
    $txtIn.Size = New-Object System.Drawing.Size(360, 24)
    $txtIn.AllowDrop = $true
    if (-not [string]::IsNullOrWhiteSpace($InputPath)) { $txtIn.Text = $InputPath }
    else { $txtIn.Text = [string](Get-CfgValue -Cfg $cfg -Name "InputPath" -Default "") }
    $form.Controls.Add($txtIn)

    $btnInFile = New-SplitButton -Text "ファイル選択..." -X 538 -Y 14 -W 104
    $btnInFile.Name = "btnInFile"
    $form.Controls.Add($btnInFile)

    $btnInDir = New-SplitButton -Text "フォルダ選択..." -X 648 -Y 14 -W 96
    $btnInDir.Name = "btnInDir"
    $form.Controls.Add($btnInDir)

    $chkSub = New-Object System.Windows.Forms.CheckBox
    $chkSub.Name = "chkSub"
    $chkSub.Text = "サブフォルダも含める"
    $chkSub.Location = New-Object System.Drawing.Point(170, 48)
    $chkSub.Size = New-Object System.Drawing.Size(200, 24)
    $chkSub.Checked = [bool](Get-CfgValue -Cfg $cfg -Name "IncludeSubfolders" -Default $false)
    $form.Controls.Add($chkSub)

    $chkKeep = New-Object System.Windows.Forms.CheckBox
    $chkKeep.Name = "chkKeep"
    $chkKeep.Text = "フォルダ入力時はサブフォルダ構成を維持する"
    $chkKeep.Location = New-Object System.Drawing.Point(380, 48)
    $chkKeep.Size = New-Object System.Drawing.Size(360, 24)
    $chkKeep.Checked = [bool](Get-CfgValue -Cfg $cfg -Name "KeepStructure" -Default $true)
    $form.Controls.Add($chkKeep)

    $form.Controls.Add((New-SplitLabel -Text "対象拡張子:" -X 16 -Y 80 -W 150))
    $txtExt = New-Object System.Windows.Forms.TextBox
    $txtExt.Name = "txtExt"
    $txtExt.Location = New-Object System.Drawing.Point(170, 80)
    $txtExt.Size = New-Object System.Drawing.Size(574, 24)
    $txtExt.Text = [string](Get-CfgValue -Cfg $cfg -Name "Extensions" -Default ".txt;.md;.csv;.log;.sh;.ps1;.tsv;.json;.xml;.yaml;.yml")
    $form.Controls.Add($txtExt)

    $form.Controls.Add((New-SplitLabel -Text "出力フォルダ:" -X 16 -Y 114 -W 150))
    $txtOut = New-Object System.Windows.Forms.TextBox
    $txtOut.Name = "txtOut"
    $txtOut.Location = New-Object System.Drawing.Point(170, 114)
    $txtOut.Size = New-Object System.Drawing.Size(460, 24)
    if (-not [string]::IsNullOrWhiteSpace($OutputDir)) { $txtOut.Text = $OutputDir }
    else { $txtOut.Text = [string](Get-CfgValue -Cfg $cfg -Name "OutputDir" -Default "") }
    if ([string]::IsNullOrWhiteSpace($txtOut.Text) -and -not [string]::IsNullOrWhiteSpace($txtIn.Text)) {
        $txtOut.Text = Get-SuggestedOutputDir -InputPath $txtIn.Text
    }
    $form.Controls.Add($txtOut)

    $btnOut = New-SplitButton -Text "参照..." -X 648 -Y 112 -W 96
    $btnOut.Name = "btnOut"
    $form.Controls.Add($btnOut)

    $grpSplit = New-Object System.Windows.Forms.GroupBox
    $grpSplit.Name = "grpSplit"
    $grpSplit.Text = "分割方法"
    $grpSplit.Location = New-Object System.Drawing.Point(16, 150)
    $grpSplit.Size = New-Object System.Drawing.Size(728, 168)
    $form.Controls.Add($grpSplit)

    $rbLines = New-Object System.Windows.Forms.RadioButton
    $rbLines.Name = "rbLines"
    $rbLines.Text = "行数で分割"
    $rbLines.Location = New-Object System.Drawing.Point(16, 28)
    $rbLines.Size = New-Object System.Drawing.Size(140, 24)
    $grpSplit.Controls.Add($rbLines)

    $grpSplit.Controls.Add((New-SplitLabel -Text "1ファイルあたりの行数:" -X 170 -Y 28 -W 160))
    $txtLines = New-Object System.Windows.Forms.TextBox
    $txtLines.Name = "txtLines"
    $txtLines.Location = New-Object System.Drawing.Point(334, 28)
    $txtLines.Size = New-Object System.Drawing.Size(80, 24)
    $txtLines.Text = [string](Get-CfgValue -Cfg $cfg -Name "LinesPerFile" -Default "1000")
    $grpSplit.Controls.Add($txtLines)

    $grpSplit.Controls.Add((New-SplitLabel -Text "先頭ヘッダー行数:" -X 430 -Y 28 -W 130))
    $txtHeader = New-Object System.Windows.Forms.TextBox
    $txtHeader.Name = "txtHeader"
    $txtHeader.Location = New-Object System.Drawing.Point(564, 28)
    $txtHeader.Size = New-Object System.Drawing.Size(70, 24)
    $txtHeader.Text = [string](Get-CfgValue -Cfg $cfg -Name "HeaderLines" -Default "0")
    $grpSplit.Controls.Add($txtHeader)

    $rbSize = New-Object System.Windows.Forms.RadioButton
    $rbSize.Name = "rbSize"
    $rbSize.Text = "ファイルサイズで分割"
    $rbSize.Location = New-Object System.Drawing.Point(16, 64)
    $rbSize.Size = New-Object System.Drawing.Size(150, 24)
    $grpSplit.Controls.Add($rbSize)

    $grpSplit.Controls.Add((New-SplitLabel -Text "上限サイズ:" -X 170 -Y 64 -W 80))
    $txtSize = New-Object System.Windows.Forms.TextBox
    $txtSize.Name = "txtSize"
    $txtSize.Location = New-Object System.Drawing.Point(254, 64)
    $txtSize.Size = New-Object System.Drawing.Size(80, 24)
    $txtSize.Text = [string](Get-CfgValue -Cfg $cfg -Name "SizeValue" -Default "500")
    $grpSplit.Controls.Add($txtSize)

    $cmbUnit = New-Object System.Windows.Forms.ComboBox
    $cmbUnit.Name = "cmbUnit"
    $cmbUnit.DropDownStyle = "DropDownList"
    $cmbUnit.Location = New-Object System.Drawing.Point(342, 64)
    $cmbUnit.Size = New-Object System.Drawing.Size(70, 24)
    [void]$cmbUnit.Items.Add("KB")
    [void]$cmbUnit.Items.Add("MB")
    $unitSaved = [string](Get-CfgValue -Cfg $cfg -Name "SizeUnit" -Default "KB")
    $cmbUnit.SelectedIndex = 0
    if ($cmbUnit.Items.Contains($unitSaved)) { $cmbUnit.SelectedItem = $unitSaved }
    $grpSplit.Controls.Add($cmbUnit)

    $grpSplit.Controls.Add((New-SplitLabel -Text "行の途中では切りません。ヘッダー行も各ファイルに付けます。" -X 424 -Y 64 -W 290))

    $rbParts = New-Object System.Windows.Forms.RadioButton
    $rbParts.Name = "rbParts"
    $rbParts.Text = "分割数（N等分）"
    $rbParts.Location = New-Object System.Drawing.Point(16, 100)
    $rbParts.Size = New-Object System.Drawing.Size(150, 24)
    $grpSplit.Controls.Add($rbParts)

    $grpSplit.Controls.Add((New-SplitLabel -Text "分割数:" -X 170 -Y 100 -W 70))
    $txtParts = New-Object System.Windows.Forms.TextBox
    $txtParts.Name = "txtParts"
    $txtParts.Location = New-Object System.Drawing.Point(244, 100)
    $txtParts.Size = New-Object System.Drawing.Size(80, 24)
    $txtParts.Text = [string](Get-CfgValue -Cfg $cfg -Name "PartCount" -Default "2")
    $grpSplit.Controls.Add($txtParts)

    $grpSplit.Controls.Add((New-SplitLabel -Text "ヘッダー行は、行数・サイズ・分割数のどの方法でも各分割ファイルの先頭に付きます。" -X 16 -Y 132 -W 690))

    $modeSaved = [string](Get-CfgValue -Cfg $cfg -Name "SplitMode" -Default "lines")
    $rbLines.Checked = $true
    if ($modeSaved -eq "size") { $rbSize.Checked = $true }
    elseif ($modeSaved -eq "parts") { $rbParts.Checked = $true }

    $grpOut = New-Object System.Windows.Forms.GroupBox
    $grpOut.Name = "grpOut"
    $grpOut.Text = "出力の改行コードと文字コード"
    $grpOut.Location = New-Object System.Drawing.Point(16, 328)
    $grpOut.Size = New-Object System.Drawing.Size(728, 118)
    $form.Controls.Add($grpOut)

    $grpOut.Controls.Add((New-SplitLabel -Text "出力の改行コード:" -X 16 -Y 28 -W 140))
    $cmbNewline = New-Object System.Windows.Forms.ComboBox
    $cmbNewline.Name = "cmbNewline"
    $cmbNewline.DropDownStyle = "DropDownList"
    $cmbNewline.Location = New-Object System.Drawing.Point(160, 26)
    $cmbNewline.Size = New-Object System.Drawing.Size(220, 24)
    [void]$cmbNewline.Items.Add("CRLF (Windows)")
    [void]$cmbNewline.Items.Add("LF (Linux / .sh)")
    [void]$cmbNewline.Items.Add("元のまま維持")
    Set-ComboByMode -Combo $cmbNewline -Mode ([string](Get-CfgValue -Cfg $cfg -Name "Newline" -Default "crlf")) -Kind "newline"
    $grpOut.Controls.Add($cmbNewline)

    $grpOut.Controls.Add((New-SplitLabel -Text "出力の文字コード:" -X 396 -Y 28 -W 130))
    $cmbEncoding = New-Object System.Windows.Forms.ComboBox
    $cmbEncoding.Name = "cmbEncoding"
    $cmbEncoding.DropDownStyle = "DropDownList"
    $cmbEncoding.Location = New-Object System.Drawing.Point(528, 26)
    $cmbEncoding.Size = New-Object System.Drawing.Size(180, 24)
    [void]$cmbEncoding.Items.Add("UTF-8 (BOMあり)")
    [void]$cmbEncoding.Items.Add("UTF-8 (BOMなし)")
    [void]$cmbEncoding.Items.Add("元のまま維持")
    Set-ComboByMode -Combo $cmbEncoding -Mode ([string](Get-CfgValue -Cfg $cfg -Name "Encoding" -Default "utf8bom")) -Kind "encoding"
    $grpOut.Controls.Add($cmbEncoding)

    $btnPresetWin = New-SplitButton -Text "Windows標準 (CRLF / UTF-8 BOM)" -X 16 -Y 66 -W 280 -H 32
    $btnPresetWin.Name = "btnPresetWin"
    $grpOut.Controls.Add($btnPresetWin)

    $btnPresetLinux = New-SplitButton -Text "Linux / .sh向け (LF / UTF-8 BOMなし)" -X 308 -Y 66 -W 300 -H 32
    $btnPresetLinux.Name = "btnPresetLinux"
    $grpOut.Controls.Add($btnPresetLinux)

    $btnStart = New-SplitButton -Text "分割開始" -X 16 -Y 458 -W 120 -H 32
    $btnStart.Name = "btnStart"
    $btnCancel = New-SplitButton -Text "中止" -X 146 -Y 458 -W 100 -H 32
    $btnCancel.Name = "btnCancel"
    $btnCancel.Enabled = $false
    $btnOpen = New-SplitButton -Text "出力フォルダを開く" -X 256 -Y 458 -W 160 -H 32
    $btnOpen.Name = "btnOpen"
    $form.Controls.Add($btnStart)
    $form.Controls.Add($btnCancel)
    $form.Controls.Add($btnOpen)

    $progress = New-Object System.Windows.Forms.ProgressBar
    $progress.Name = "progress"
    $progress.Location = New-Object System.Drawing.Point(16, 502)
    $progress.Size = New-Object System.Drawing.Size(728, 22)
    $progress.Minimum = 0
    $progress.Maximum = 100
    $form.Controls.Add($progress)

    $lblStatus = New-SplitLabel -Text "待機中" -X 16 -Y 530 -W 728 -H 22
    $lblStatus.Name = "lblStatus"
    if ($script:ConfigLoadWarning) { $lblStatus.Text = $script:ConfigLoadWarning }
    $form.Controls.Add($lblStatus)

    $txtLog = New-Object System.Windows.Forms.TextBox
    $txtLog.Name = "txtLog"
    $txtLog.Location = New-Object System.Drawing.Point(16, 558)
    $txtLog.Size = New-Object System.Drawing.Size(728, 166)
    $txtLog.Multiline = $true
    $txtLog.ScrollBars = "Vertical"
    $txtLog.ReadOnly = $true
    $txtLog.BackColor = [System.Drawing.Color]::White
    $form.Controls.Add($txtLog)

    $applyDrop = {
        param($path)
        if ([string]::IsNullOrWhiteSpace($path)) { return }
        $txtIn.Text = $path
        if ([string]::IsNullOrWhiteSpace($txtOut.Text)) {
            $txtOut.Text = Get-SuggestedOutputDir -InputPath $path
        }
    }.GetNewClosure()

    $onDragEnter = {
        param($s, $e)
        if ($e.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
            $e.Effect = [System.Windows.Forms.DragDropEffects]::Copy
        }
    }
    $onDragDrop = {
        param($s, $e)
        $files = $e.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
        if ($files -and $files.Length -gt 0) { & $applyDrop $files[0] }
    }.GetNewClosure()
    $txtIn.Add_DragEnter($onDragEnter)
    $txtIn.Add_DragDrop($onDragDrop)
    $form.Add_DragEnter($onDragEnter)
    $form.Add_DragDrop($onDragDrop)

    $btnInFile.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Title = "分割するテキストファイルを選択してください"
        $dlg.Filter = "テキストファイル (*.txt;*.md;*.csv;*.log;*.sh;*.ps1;*.tsv;*.json;*.xml;*.yaml;*.yml)|*.txt;*.md;*.csv;*.log;*.sh;*.ps1;*.tsv;*.json;*.xml;*.yaml;*.yml|すべてのファイル (*.*)|*.*"
        $cur = $txtIn.Text.Trim()
        if ($cur -and (Test-Path -LiteralPath $cur -PathType Leaf)) { $dlg.InitialDirectory = Split-Path -Parent $cur }
        elseif ($cur -and (Test-Path -LiteralPath $cur -PathType Container)) { $dlg.InitialDirectory = $cur }
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $txtIn.Text = $dlg.FileName
            if ([string]::IsNullOrWhiteSpace($txtOut.Text)) { $txtOut.Text = Get-SuggestedOutputDir -InputPath $dlg.FileName }
        }
    }.GetNewClosure())

    $btnInDir.Add_Click({
        $selected = [ModernFolderPickerTextSplitter]::ShowDialog("入力フォルダを選択してください", $txtIn.Text.Trim())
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
        $selected = [ModernFolderPickerTextSplitter]::ShowDialog("出力フォルダを選択してください", $initial)
        if ($selected) { $txtOut.Text = $selected }
    }.GetNewClosure())

    $txtIn.Add_Leave({
        if (-not [string]::IsNullOrWhiteSpace($txtIn.Text) -and [string]::IsNullOrWhiteSpace($txtOut.Text)) {
            $txtOut.Text = Get-SuggestedOutputDir -InputPath $txtIn.Text
        }
    }.GetNewClosure())

    $btnPresetWin.Add_Click({
        $cmbNewline.SelectedIndex = 0
        $cmbEncoding.SelectedIndex = 0
    }.GetNewClosure())

    $btnPresetLinux.Add_Click({
        $cmbNewline.SelectedIndex = 1
        $cmbEncoding.SelectedIndex = 1
    }.GetNewClosure())

    $btnOpen.Add_Click({
        $p = $txtOut.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($p) -or -not (Test-Path -LiteralPath $p -PathType Container)) {
            [void][System.Windows.Forms.MessageBox]::Show("出力フォルダがまだありません。", "テキスト分割", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
            return
        }
        Start-Process -FilePath "explorer.exe" -ArgumentList @($p)
    }.GetNewClosure())

    $btnCancel.Add_Click({
        $script:CancelRequested = $true
        [TextSplitterEngine]::RequestCancel()
        $lblStatus.Text = "中止を受け付けました。現在のファイルの処理が終わると止まります。"
    }.GetNewClosure())

    $saveUiConfig = {
        $mode = "lines"
        if ($rbSize.Checked) { $mode = "size" }
        elseif ($rbParts.Checked) { $mode = "parts" }
        try {
            Save-TextSplitterConfig -Values @{
                InputPath         = $txtIn.Text.Trim()
                OutputDir         = $txtOut.Text.Trim()
                IncludeSubfolders = [bool]$chkSub.Checked
                KeepStructure     = [bool]$chkKeep.Checked
                Extensions        = $txtExt.Text.Trim()
                SplitMode         = $mode
                LinesPerFile      = $txtLines.Text.Trim()
                HeaderLines       = $txtHeader.Text.Trim()
                SizeValue         = $txtSize.Text.Trim()
                SizeUnit          = [string]$cmbUnit.SelectedItem
                PartCount         = $txtParts.Text.Trim()
                Newline           = (Get-NewlineModeFromLabel -Label ([string]$cmbNewline.SelectedItem))
                Encoding          = (Get-EncodingModeFromLabel -Label ([string]$cmbEncoding.SelectedItem))
            }
        } catch {
            $lblStatus.Text = "設定ファイルを保存できませんでした: $($_.Exception.Message)"
        }
    }.GetNewClosure()

    $btnStart.Add_Click({
        $inPath = $txtIn.Text.Trim().Trim('"')
        $outPath = $txtOut.Text.Trim().Trim('"')
        if ([string]::IsNullOrWhiteSpace($outPath) -and -not [string]::IsNullOrWhiteSpace($inPath)) {
            $outPath = Get-SuggestedOutputDir -InputPath $inPath
            $txtOut.Text = $outPath
        }
        if ([string]::IsNullOrWhiteSpace($inPath) -or -not (Test-Path -LiteralPath $inPath)) {
            [void][System.Windows.Forms.MessageBox]::Show("有効なファイルまたはフォルダを選択してください。", "テキスト分割", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }
        if ([string]::IsNullOrWhiteSpace($outPath)) {
            [void][System.Windows.Forms.MessageBox]::Show("出力フォルダを指定してください。", "テキスト分割", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }

        $mode = "lines"
        if ($rbSize.Checked) { $mode = "size" }
        elseif ($rbParts.Checked) { $mode = "parts" }

        $linesVal = 0
        $headerVal = 0
        $partsVal = 0
        $sizeVal = 0.0
        if (-not [int]::TryParse($txtLines.Text.Trim(), [ref]$linesVal) -or $linesVal -lt 1) {
            [void][System.Windows.Forms.MessageBox]::Show("1ファイルあたりの行数は 1 以上の整数で入力してください。", "テキスト分割", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }
        if (-not [int]::TryParse($txtHeader.Text.Trim(), [ref]$headerVal) -or $headerVal -lt 0) {
            [void][System.Windows.Forms.MessageBox]::Show("先頭ヘッダー行数は 0 以上の整数で入力してください。", "テキスト分割", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }
        if (-not [double]::TryParse($txtSize.Text.Trim(), [ref]$sizeVal) -or $sizeVal -le 0) {
            [void][System.Windows.Forms.MessageBox]::Show("上限サイズは 0 より大きい数値で入力してください。", "テキスト分割", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }
        if (-not [int]::TryParse($txtParts.Text.Trim(), [ref]$partsVal) -or $partsVal -lt 1) {
            [void][System.Windows.Forms.MessageBox]::Show("分割数は 1 以上の整数で入力してください。", "テキスト分割", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }

        & $saveUiConfig

        $opt = New-SplitOptions -Mode $mode -Lines $linesVal -Header $headerVal -Size $sizeVal -Unit ([string]$cmbUnit.SelectedItem) -Parts $partsVal -NewlineMode (Get-NewlineModeFromLabel -Label ([string]$cmbNewline.SelectedItem)) -EncodingMode (Get-EncodingModeFromLabel -Label ([string]$cmbEncoding.SelectedItem)) -Subfolders ([bool]$chkSub.Checked) -Structure ([bool]$chkKeep.Checked) -Ext $txtExt.Text.Trim()

        $txtLog.Clear()
        $progress.Value = 0
        $btnStart.Enabled = $false
        $btnCancel.Enabled = $true
        $script:CancelRequested = $false
        [TextSplitterEngine]::ResetCancel()
        $script:UiLog = $txtLog
        $script:UiProgress = $progress
        $script:UiStatus = $lblStatus
        $script:UiPump = { [System.Windows.Forms.Application]::DoEvents() }
        try {
            $sum = Invoke-TextSplit -InPath $inPath -OutDir $outPath -Options $opt
            $lblStatus.Text = ("{0}  成功 {1} / 出力 {2} / エラー {3}" -f $sum.Message, $sum.Succeeded, $sum.Parts, $sum.Errors)
            if ($sum.ExitCode -eq 0) { $progress.Value = 100 }
        } catch {
            $lblStatus.Text = "エラー: $($_.Exception.Message)"
            $txtLog.AppendText($lblStatus.Text + [Environment]::NewLine)
        } finally {
            $btnStart.Enabled = $true
            $btnCancel.Enabled = $false
            $script:UiPump = $null
        }
    }.GetNewClosure())

    $form.Add_FormClosing({
        $script:CancelRequested = $true
        [TextSplitterEngine]::RequestCancel()
        & $saveUiConfig
    }.GetNewClosure())

    return $form
}

if ($Headless) {
    $keep = $true
    if ($PSBoundParameters.ContainsKey("KeepStructure")) { $keep = [bool]$KeepStructure }
    $opt = New-SplitOptions -Mode $SplitMode -Lines $LinesPerFile -Header $HeaderLines -Size $SizeValue -Unit $SizeUnit -Parts $PartCount -NewlineMode $Newline -EncodingMode $Encoding -Subfolders ([bool]$IncludeSubfolders) -Structure $keep -Ext $Extensions
    [TextSplitterEngine]::ResetCancel()
    $script:CancelRequested = $false
    $sum = Invoke-TextSplit -InPath $InputPath -OutDir $OutputDir -Options $opt
    Write-SplitSummary -Summary $sum -InPath $InputPath -OutDir $OutputDir
    exit $sum.ExitCode
}

if ($MyInvocation.InvocationName -eq '.') { return }

$form = New-TextSplitterForm
[void]$form.ShowDialog()
