<#
.SYNOPSIS
    Markdown → しおり付き PDF 変換 ＆ 画像フォルダ → Markdown 生成 統合 GUI ツール（Python 不要・Windows 標準 Edge＋純 C# エンジン）
.DESCRIPTION
    md_to_pdf_win.py と generate_image_markdown.py を Windows PowerShell 5.1 + C# 5.0 WinForms GUI として完全ネイティブ移植したツールです。
    外部 DLL・Python 不要で、Windows 標準の Microsoft Edge（または Chrome）のヘッドレス印刷と
    純 C# の PDF しおり（UTF-16BE / H1 ボールド / H2 階層）・N-up 集約・セクション改ページ後処理エンジンで動作します。
.PARAMETER NoGui
    GUI を起動せず、関数と C# クラスのみを読み込みます（ドットソース・自動テスト用）。
.PARAMETER SuppressDialogs
    完了・エラー時の MessageBox 表示を抑止します（自動テスト用）。
#>
[CmdletBinding()]
param(
    [switch]$NoGui,
    [switch]$SuppressDialogs
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:AppTitle = 'Markdown → しおり付き PDF ＆ 画像・複数MD統合ツール'
$script:ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$script:SettingsPath = Join-Path $script:ScriptDir 'md_to_pdf_gui_settings.json'

# ==============================================================================
# Pure C# 5.0 Core Engine (Zero external DLLs)
# ==============================================================================
$script:MdToPdfCsSource = @'
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

namespace MdToPdfTool
{
    public class BookmarkSpec
    {
        public string Id;
        public int Level;
        public string Title;
        public int PageIndex;
        public double LeftX;
        public double TopY;
        public bool Found;

        public BookmarkSpec()
        {
            PageIndex = -1;
            LeftX = 0.0;
            TopY = 0.0;
            Found = false;
        }
    }

    public class ConvertOptions
    {
        public string PaperSize;
        public string BreakHeading;
        public bool ImageBreakBefore;
        public bool ImageBreakAfter;
        public int Columns;
        public string TilePaperSize;
        public bool SectionBreak;
        public bool HasBookmarkX;
        public double BookmarkXMm;
        public string MmdcPath;
        public bool FolderHierarchyBookmarks;

        public ConvertOptions()
        {
            PaperSize = "A4";
            BreakHeading = "h1";
            ImageBreakBefore = true;
            ImageBreakAfter = true;
            Columns = 1;
            TilePaperSize = "";
            SectionBreak = false;
            HasBookmarkX = false;
            BookmarkXMm = 0.0;
            MmdcPath = "";
            FolderHierarchyBookmarks = true;
        }
    }

    public class ImageMarkdownResult
    {
        public string OutputPath;
        public int ImageCount;
        public int FolderCount;
        public string Markdown;
    }

    public static class ImageMarkdownGenerator
    {
        private static readonly HashSet<string> ImageExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp", ".tif", ".tiff", ".svg"
        };

        public static ImageMarkdownResult Generate(string inputDir, string outputMdPath)
        {
            if (string.IsNullOrEmpty(inputDir) || !Directory.Exists(inputDir))
                throw new DirectoryNotFoundException("入力フォルダが存在しないか、フォルダではありません: " + inputDir);

            string baseFull = Path.GetFullPath(inputDir).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            List<string> allFiles = new List<string>();
            CollectFilesRecursive(baseFull, allFiles);

            List<string> relPaths = new List<string>();
            for (int i = 0; i < allFiles.Count; i++)
            {
                string f = allFiles[i];
                string ext = Path.GetExtension(f);
                if (string.IsNullOrEmpty(ext) || !ImageExtensions.Contains(ext)) continue;
                string rel = f.Substring(baseFull.Length).TrimStart(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                rel = rel.Replace('\\', '/');
                relPaths.Add(rel);
            }

            relPaths.Sort(StringComparer.Ordinal);

            Dictionary<string, List<string>> grouped = new Dictionary<string, List<string>>(StringComparer.Ordinal);
            for (int i = 0; i < relPaths.Count; i++)
            {
                string rp = relPaths[i];
                int slash = rp.LastIndexOf('/');
                string dirKey = slash >= 0 ? rp.Substring(0, slash) : ".";
                List<string> list;
                if (!grouped.TryGetValue(dirKey, out list))
                {
                    list = new List<string>();
                    grouped[dirKey] = list;
                }
                list.Add(rp);
            }

            List<string> dirs = new List<string>(grouped.Keys);
            dirs.Sort(StringComparer.Ordinal);

            List<string> lines = new List<string>();
            for (int i = 0; i < dirs.Count; i++)
            {
                string d = dirs[i];
                List<string> imgs = grouped[d];
                if (d != ".")
                {
                    if (lines.Count > 0) lines.Add("");
                    lines.Add("# " + d);
                }
                for (int j = 0; j < imgs.Count; j++)
                {
                    lines.Add("![image](" + imgs[j] + ")");
                }
            }

            string md = lines.Count > 0 ? (string.Join("\n", lines.ToArray()) + "\n") : "";

            if (!string.IsNullOrEmpty(outputMdPath))
            {
                string outFull = Path.GetFullPath(outputMdPath);
                string parent = Path.GetDirectoryName(outFull);
                if (!string.IsNullOrEmpty(parent) && !Directory.Exists(parent))
                    Directory.CreateDirectory(parent);
                File.WriteAllText(outFull, md, new UTF8Encoding(false));
            }

            ImageMarkdownResult res = new ImageMarkdownResult();
            res.OutputPath = outputMdPath;
            res.ImageCount = relPaths.Count;
            res.FolderCount = dirs.Count;
            res.Markdown = md;
            return res;
        }

        private static void CollectFilesRecursive(string dir, List<string> outFiles)
        {
            string[] files = Directory.GetFiles(dir);
            for (int i = 0; i < files.Length; i++) outFiles.Add(files[i]);
            string[] subdirs = Directory.GetDirectories(dir);
            for (int i = 0; i < subdirs.Length; i++) CollectFilesRecursive(subdirs[i], outFiles);
        }
    }

    public static class ModernFolderPicker
    {
        [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
        private static extern void SHCreateItemFromParsingName(
            string pszPath, IntPtr pbc, [In] ref Guid riid,
            [MarshalAs(UnmanagedType.Interface)] out IShellItem ppv);

        public static string ShowDialog(string title, string initialDir)
        {
            IFileOpenDialog dlg = (IFileOpenDialog)new FileOpenDialogRCW();
            uint options;
            dlg.GetOptions(out options);
            // FOS_PICKFOLDERS (0x20) | FOS_FORCEFILESYSTEM (0x40) | FOS_PATHMUSTEXIST (0x800)
            dlg.SetOptions(options | 0x20 | 0x40 | 0x800);
            if (!string.IsNullOrEmpty(title))
            {
                dlg.SetTitle(title);
            }
            if (!string.IsNullOrEmpty(initialDir) && Directory.Exists(initialDir))
            {
                Guid shellItemGuid = new Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE");
                IShellItem folderItem;
                try
                {
                    SHCreateItemFromParsingName(initialDir, IntPtr.Zero, ref shellItemGuid, out folderItem);
                    dlg.SetFolder(folderItem);
                }
                catch { }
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
        private interface IFileOpenDialog
        {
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
        private interface IShellItem
        {
            void BindToHandler(IntPtr pbc, [In] ref Guid bhid, [In] ref Guid riid, out IntPtr ppv);
            void GetParent(out IShellItem ppsi);
            void GetDisplayName(uint sigdnName, [MarshalAs(UnmanagedType.LPWStr)] out string ppszName);
            void GetAttributes(uint sfgaoMask, out uint psfgaoAttribs);
            void Compare(IShellItem psi, uint hint, out int piOrder);
        }
    }

    public class MarkdownMergeResult
    {
        public string OutputPath;
        public int FileCount;
        public int FolderCount;
        public List<string> Files;
        public string Markdown;

        public MarkdownMergeResult()
        {
            Files = new List<string>();
        }
    }

    public static class MarkdownFolderMerger
    {
        public static MarkdownMergeResult Merge(string inputDir, string outputMdPath, bool shiftInternalHeadings, bool rebaseRelativeImages)
        {
            if (string.IsNullOrEmpty(inputDir) || !Directory.Exists(inputDir))
                throw new DirectoryNotFoundException("入力フォルダが存在しないか、フォルダではありません: " + inputDir);

            string baseFull = Path.GetFullPath(inputDir).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            string outFull = !string.IsNullOrEmpty(outputMdPath) ? Path.GetFullPath(outputMdPath) : "";
            string outDirFull = !string.IsNullOrEmpty(outFull) ? Path.GetDirectoryName(outFull) : baseFull;
            if (string.IsNullOrEmpty(outDirFull)) outDirFull = baseFull;

            List<string> mdFiles = new List<string>();
            CollectMarkdownTree(baseFull, outFull, mdFiles);

            HashSet<string> folderSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            List<string> relFileList = new List<string>();
            StringBuilder sb = new StringBuilder();

            for (int i = 0; i < mdFiles.Count; i++)
            {
                string full = mdFiles[i];
                string rel = full.Substring(baseFull.Length).TrimStart(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                string relWin = rel.Replace('/', '\\');
                relFileList.Add(relWin);

                int lastSep = relWin.LastIndexOf('\\');
                string dirKey = lastSep >= 0 ? relWin.Substring(0, lastSep) : ".";
                folderSet.Add(dirKey);

                string heading = relWin;
                if (heading.EndsWith(".md", StringComparison.OrdinalIgnoreCase))
                    heading = heading.Substring(0, heading.Length - 3);

                string rawBody = File.ReadAllText(full, Encoding.UTF8);
                if (rawBody.Length > 0 && rawBody[0] == '\uFEFF')
                    rawBody = rawBody.Substring(1);

                string srcDir = Path.GetDirectoryName(full);
                string processed = ProcessBody(rawBody, srcDir, outDirFull, shiftInternalHeadings, rebaseRelativeImages);

                if (i > 0) sb.Append("\n\n");
                sb.Append("# ").Append(heading).Append("\n");
                if (!string.IsNullOrEmpty(processed))
                {
                    sb.Append("\n").Append(processed);
                }
            }

            string merged = sb.Length > 0 ? (sb.ToString().TrimEnd('\r', '\n') + "\n") : "";

            if (!string.IsNullOrEmpty(outFull))
            {
                string parent = Path.GetDirectoryName(outFull);
                if (!string.IsNullOrEmpty(parent) && !Directory.Exists(parent))
                    Directory.CreateDirectory(parent);
                File.WriteAllText(outFull, merged, new UTF8Encoding(true));
            }

            MarkdownMergeResult res = new MarkdownMergeResult();
            res.OutputPath = !string.IsNullOrEmpty(outFull) ? outFull : outputMdPath;
            res.FileCount = mdFiles.Count;
            res.FolderCount = folderSet.Count;
            res.Files = relFileList;
            res.Markdown = merged;
            return res;
        }

        private static void CollectMarkdownTree(string dir, string outFull, List<string> outFiles)
        {
            string[] files = Directory.GetFiles(dir, "*.md");
            Array.Sort(files, StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < files.Length; i++)
            {
                string full = Path.GetFullPath(files[i]);
                if (!string.IsNullOrEmpty(outFull) && string.Equals(full, outFull, StringComparison.OrdinalIgnoreCase))
                    continue;
                outFiles.Add(full);
            }

            string[] subdirs = Directory.GetDirectories(dir);
            Array.Sort(subdirs, StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < subdirs.Length; i++)
            {
                CollectMarkdownTree(subdirs[i], outFull, outFiles);
            }
        }

        private static string ProcessBody(string body, string srcDir, string outDir, bool shiftHeadings, bool rebaseImages)
        {
            string normalized = body.Replace("\r\n", "\n").Replace("\r", "\n");
            string[] lines = normalized.Split('\n');
            List<string> outLines = new List<string>(lines.Length);

            bool inFence = false;
            char fenceChar = '\0';
            int fenceLen = 0;

            for (int i = 0; i < lines.Length; i++)
            {
                string line = lines[i];
                string trimmed = line.TrimStart();

                if (!inFence)
                {
                    Match fm = Regex.Match(trimmed, @"^(`{3,}|~{3,})");
                    if (fm.Success)
                    {
                        inFence = true;
                        fenceChar = fm.Groups[1].Value[0];
                        fenceLen = fm.Groups[1].Value.Length;
                        outLines.Add(line);
                        continue;
                    }
                }
                else
                {
                    int cnt = 0;
                    while (cnt < trimmed.Length && trimmed[cnt] == fenceChar) cnt++;
                    if (cnt >= fenceLen && trimmed.Substring(cnt).Trim().Length == 0)
                    {
                        inFence = false;
                    }
                    outLines.Add(line);
                    continue;
                }

                string cur = line;
                if (shiftHeadings)
                {
                    Match hm = Regex.Match(cur, @"^(\s*)(#{1,6})(\s+.*)$");
                    if (hm.Success)
                    {
                        string hashes = hm.Groups[2].Value;
                        if (hashes.Length < 6) hashes = "#" + hashes;
                        cur = hm.Groups[1].Value + hashes + hm.Groups[3].Value;
                    }
                }

                if (rebaseImages && cur.IndexOf("![", StringComparison.Ordinal) >= 0)
                {
                    cur = RebaseImageLinksInLine(cur, srcDir, outDir);
                }

                outLines.Add(cur);
            }

            return string.Join("\n", outLines.ToArray()).Trim('\n');
        }

        private static string RebaseImageLinksInLine(string line, string srcDir, string outDir)
        {
            return Regex.Replace(line, @"!\[([^\]]*)\]\(([^)]+)\)", delegate(Match m)
            {
                string alt = m.Groups[1].Value;
                string rawTarget = m.Groups[2].Value.Trim();
                if (string.IsNullOrEmpty(rawTarget)) return m.Value;

                string imgPath = rawTarget;
                string suffix = "";
                bool angleWrapped = false;

                if (rawTarget.StartsWith("<"))
                {
                    int closeIdx = rawTarget.IndexOf('>');
                    if (closeIdx > 1)
                    {
                        imgPath = rawTarget.Substring(1, closeIdx - 1).Trim();
                        suffix = rawTarget.Substring(closeIdx + 1);
                        angleWrapped = true;
                    }
                }
                else
                {
                    Match tm = Regex.Match(rawTarget, @"^(.+?)(\s+[""'].*[""']\s*)$");
                    if (tm.Success)
                    {
                        imgPath = tm.Groups[1].Value.Trim();
                        suffix = tm.Groups[2].Value;
                    }
                }

                if (IsExternalOrAbsoluteImagePath(imgPath)) return m.Value;

                try
                {
                    string nativeRel = imgPath.Replace('/', Path.DirectorySeparatorChar).Replace('\\', Path.DirectorySeparatorChar);
                    string absImg = Path.GetFullPath(Path.Combine(srcDir, nativeRel));
                    string rebased = MakeRelativePath(outDir, absImg);
                    if (angleWrapped)
                        return "![" + alt + "](<" + rebased + ">" + suffix + ")";
                    return "![" + alt + "](" + rebased + suffix + ")";
                }
                catch
                {
                    return m.Value;
                }
            });
        }

        private static bool IsExternalOrAbsoluteImagePath(string p)
        {
            if (string.IsNullOrEmpty(p)) return true;
            if (p.StartsWith("http://", StringComparison.OrdinalIgnoreCase)) return true;
            if (p.StartsWith("https://", StringComparison.OrdinalIgnoreCase)) return true;
            if (p.StartsWith("data:", StringComparison.OrdinalIgnoreCase)) return true;
            if (p.StartsWith("file://", StringComparison.OrdinalIgnoreCase)) return true;
            if (p.StartsWith("//") || p.StartsWith("/") || p.StartsWith("\\") || p.StartsWith("#")) return true;
            if (p.Length >= 3 && char.IsLetter(p[0]) && p[1] == ':' && (p[2] == '\\' || p[2] == '/')) return true;
            return false;
        }

        private static string MakeRelativePath(string fromDir, string toFile)
        {
            string fromFull = Path.GetFullPath(fromDir).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            string toFull = Path.GetFullPath(toFile);

            string fromRoot = Path.GetPathRoot(fromFull) ?? "";
            string toRoot = Path.GetPathRoot(toFull) ?? "";
            if (!string.Equals(fromRoot, toRoot, StringComparison.OrdinalIgnoreCase))
            {
                return toFull.Replace('\\', '/');
            }

            string fromRest = fromFull.Substring(fromRoot.Length);
            string toRest = toFull.Substring(toRoot.Length);

            char[] seps = new char[] { Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar };
            string[] fromParts = fromRest.Split(seps, StringSplitOptions.RemoveEmptyEntries);
            string[] toParts = toRest.Split(seps, StringSplitOptions.RemoveEmptyEntries);

            int common = 0;
            int minLen = Math.Min(fromParts.Length, toParts.Length);
            while (common < minLen && string.Equals(fromParts[common], toParts[common], StringComparison.OrdinalIgnoreCase))
            {
                common++;
            }

            List<string> rel = new List<string>();
            for (int i = common; i < fromParts.Length; i++) rel.Add("..");
            for (int i = common; i < toParts.Length; i++) rel.Add(toParts[i]);

            if (rel.Count == 0) return ".";
            return string.Join("/", rel.ToArray());
        }
    }


    public class HtmlBuildResult
    {
        public string Html;
        public List<BookmarkSpec> Bookmarks;
        public List<string> Logs;

        public HtmlBuildResult()
        {
            Bookmarks = new List<BookmarkSpec>();
            Logs = new List<string>();
        }
    }

    public static class MarkdownHtmlBuilder
    {
        public const string BookmarkUrlPrefix = "https://mdpdf.bm.invalid/";

        public static readonly Dictionary<string, double[]> PaperDimsMm = new Dictionary<string, double[]>(StringComparer.OrdinalIgnoreCase)
        {
            { "A0", new double[] { 841.0, 1189.0 } },
            { "A1", new double[] { 594.0, 841.0 } },
            { "A2", new double[] { 420.0, 594.0 } },
            { "A3", new double[] { 297.0, 420.0 } },
            { "A4", new double[] { 210.0, 297.0 } },
            { "A5", new double[] { 148.0, 210.0 } },
            { "B4", new double[] { 250.0, 354.0 } },
            { "B5", new double[] { 176.0, 250.0 } },
            { "Letter", new double[] { 215.9, 279.4 } },
            { "Legal", new double[] { 215.9, 355.6 } }
        };

        private static readonly Dictionary<string, string> CssPaperNames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { "A0", "A0" }, { "A1", "A1" }, { "A2", "A2" }, { "A3", "A3" },
            { "A4", "A4" }, { "A5", "A5" }, { "B4", "B4" }, { "B5", "B5" },
            { "Letter", "letter" }, { "Legal", "legal" }
        };

        public static HtmlBuildResult Build(string mdText, string baseDir, ConvertOptions opt)
        {
            if (opt == null) opt = new ConvertOptions();
            HtmlBuildResult result = new HtmlBuildResult();
            string normalized = (mdText ?? "").Replace("\r\n", "\n").Replace("\r", "\n");
            normalized = NormalizeH1WithoutSpace(normalized);
            normalized = EnsureBlankLineBeforeH1(normalized);

            string[] lines = normalized.Split('\n');
            StringBuilder body = new StringBuilder();

            int bmCounter = 0;
            int figCounter = 0;
            bool firstH1Seen = false;

            int i = 0;
            while (i < lines.Length)
            {
                string line = lines[i];
                string trimmed = line.Trim();

                // Empty line
                if (trimmed.Length == 0)
                {
                    i++;
                    continue;
                }

                // Fenced code block (``` or ~~~)
                Match fenceMatch = Regex.Match(line, @"^\s*(`{3,}|~{3,})\s*([^\s]*).*$");
                if (fenceMatch.Success)
                {
                    string fenceToken = fenceMatch.Groups[1].Value;
                    char fenceChar = fenceToken[0];
                    int fenceLen = fenceToken.Length;
                    string lang = fenceMatch.Groups[2].Value.Trim().ToLowerInvariant();
                    StringBuilder codeSb = new StringBuilder();
                    i++;
                    while (i < lines.Length)
                    {
                        string cl = lines[i];
                        string ct = cl.Trim();
                        if (ct.Length >= fenceLen && AllSameChar(ct, fenceChar))
                        {
                            i++;
                            break;
                        }
                        if (codeSb.Length > 0) codeSb.Append("\n");
                        codeSb.Append(cl);
                        i++;
                    }

                    if (lang == "mermaid")
                    {
                        figCounter++;
                        string figTitle = "図" + figCounter.ToString(CultureInfo.InvariantCulture);
                        string bmId = NextBookmarkId(ref bmCounter);
                        BookmarkSpec spec = new BookmarkSpec();
                        spec.Id = bmId;
                        spec.Level = 2;
                        spec.Title = figTitle;
                        result.Bookmarks.Add(spec);

                        string anchor = MakeAnchorHtml(bmId);
                        string dataUri = TryRenderMermaidToDataUri(codeSb.ToString(), opt.MmdcPath, result.Logs);
                        if (!string.IsNullOrEmpty(dataUri))
                        {
                            body.Append("<div class=\"mermaid-diagram-wrapper\">");
                            body.Append(anchor);
                            body.Append("<img src=\"").Append(dataUri).Append("\" alt=\"").Append(HtmlEscape(figTitle)).Append("\" />");
                            body.Append("</div>\n");
                        }
                        else
                        {
                            body.Append("<div class=\"mermaid-fallback-wrapper\">");
                            body.Append(anchor);
                            body.Append("<pre class=\"mermaid-fallback\"><code>");
                            body.Append(HtmlEscape(codeSb.ToString()));
                            body.Append("</code></pre></div>\n");
                        }
                    }
                    else
                    {
                        body.Append("<pre><code");
                        if (!string.IsNullOrEmpty(lang))
                            body.Append(" class=\"language-").Append(HtmlEscape(lang)).Append("\"");
                        body.Append(">").Append(HtmlEscape(codeSb.ToString())).Append("</code></pre>\n");
                    }
                    continue;
                }

                // ATX Heading (# .. ######)
                Match headMatch = Regex.Match(line, @"^\s*(#{1,6})\s+(.+?)\s*$");
                if (headMatch.Success)
                {
                    int level = headMatch.Groups[1].Value.Length;
                    string rawTitle = Regex.Replace(headMatch.Groups[2].Value, @"\s+#+\s*$", "").Trim();
                    string plainTitle = StripInlineMarkdown(rawTitle);
                    string renderedTitle = RenderInline(rawTitle, baseDir);

                    string extraClass = "";
                    string anchorHtml = "";
                    if (level == 1)
                    {
                        if (!firstH1Seen)
                        {
                            extraClass = " class=\"first-h1\"";
                            firstH1Seen = true;
                        }
                        string bmId = NextBookmarkId(ref bmCounter);
                        BookmarkSpec spec = new BookmarkSpec();
                        spec.Id = bmId;
                        spec.Level = 1;
                        spec.Title = plainTitle;
                        result.Bookmarks.Add(spec);
                        anchorHtml = MakeAnchorHtml(bmId);
                    }
                    else if (level == 2)
                    {
                        string bmId = NextBookmarkId(ref bmCounter);
                        BookmarkSpec spec = new BookmarkSpec();
                        spec.Id = bmId;
                        spec.Level = 2;
                        spec.Title = plainTitle;
                        result.Bookmarks.Add(spec);
                        anchorHtml = MakeAnchorHtml(bmId);
                    }

                    body.Append("<h").Append(level).Append(extraClass).Append(">")
                        .Append(anchorHtml).Append(renderedTitle)
                        .Append("</h").Append(level).Append(">\n");
                    i++;
                    continue;
                }

                // Horizontal rule
                if (Regex.IsMatch(trimmed, @"^([-*_])(\s*\1){2,}$"))
                {
                    body.Append("<hr />\n");
                    i++;
                    continue;
                }

                // Table (header row + separator row)
                if (i + 1 < lines.Length && IsTableRow(line) && IsTableSeparator(lines[i + 1]))
                {
                    List<string> headers = SplitTableCells(line);
                    List<string> aligns = ParseTableAligns(lines[i + 1]);
                    i += 2;
                    body.Append("<table><thead><tr>");
                    for (int c = 0; c < headers.Count; c++)
                    {
                        string al = c < aligns.Count ? aligns[c] : "";
                        body.Append("<th");
                        if (!string.IsNullOrEmpty(al)) body.Append(" style=\"text-align:").Append(al).Append(";\"");
                        body.Append(">").Append(RenderInline(headers[c], baseDir)).Append("</th>");
                    }
                    body.Append("</tr></thead><tbody>\n");
                    while (i < lines.Length && IsTableRow(lines[i]) && lines[i].Trim().Length > 0)
                    {
                        List<string> cells = SplitTableCells(lines[i]);
                        body.Append("<tr>");
                        for (int c = 0; c < headers.Count; c++)
                        {
                            string cellVal = c < cells.Count ? cells[c] : "";
                            string al = c < aligns.Count ? aligns[c] : "";
                            body.Append("<td");
                            if (!string.IsNullOrEmpty(al)) body.Append(" style=\"text-align:").Append(al).Append(";\"");
                            body.Append(">").Append(RenderInline(cellVal, baseDir)).Append("</td>");
                        }
                        body.Append("</tr>\n");
                        i++;
                    }
                    body.Append("</tbody></table>\n");
                    continue;
                }

                // Blockquote
                if (Regex.IsMatch(line, @"^\s*>"))
                {
                    StringBuilder bq = new StringBuilder();
                    while (i < lines.Length && Regex.IsMatch(lines[i], @"^\s*>"))
                    {
                        string stripped = Regex.Replace(lines[i], @"^\s*>\s?", "");
                        if (bq.Length > 0) bq.Append("<br />");
                        bq.Append(RenderInline(stripped, baseDir));
                        i++;
                    }
                    body.Append("<blockquote><p>").Append(bq.ToString()).Append("</p></blockquote>\n");
                    continue;
                }

                // Unordered list
                if (Regex.IsMatch(line, @"^\s*[-*+]\s+"))
                {
                    body.Append("<ul>\n");
                    while (i < lines.Length && Regex.IsMatch(lines[i], @"^\s*[-*+]\s+"))
                    {
                        string item = Regex.Replace(lines[i], @"^\s*[-*+]\s+", "");
                        body.Append("<li>").Append(RenderInline(item, baseDir)).Append("</li>\n");
                        i++;
                    }
                    body.Append("</ul>\n");
                    continue;
                }

                // Ordered list
                if (Regex.IsMatch(line, @"^\s*\d+\.\s+"))
                {
                    body.Append("<ol>\n");
                    while (i < lines.Length && Regex.IsMatch(lines[i], @"^\s*\d+\.\s+"))
                    {
                        string item = Regex.Replace(lines[i], @"^\s*\d+\.\s+", "");
                        body.Append("<li>").Append(RenderInline(item, baseDir)).Append("</li>\n");
                        i++;
                    }
                    body.Append("</ol>\n");
                    continue;
                }

                // Standalone image line: ![alt](src)
                Match soloImg = Regex.Match(trimmed, @"^!\[([^\]]*)\]\(([^)]+)\)$");
                if (soloImg.Success)
                {
                    figCounter++;
                    string figTitle = "図" + figCounter.ToString(CultureInfo.InvariantCulture);
                    string bmId = NextBookmarkId(ref bmCounter);
                    BookmarkSpec spec = new BookmarkSpec();
                    spec.Id = bmId;
                    spec.Level = 2;
                    spec.Title = figTitle;
                    result.Bookmarks.Add(spec);

                    string alt = soloImg.Groups[1].Value;
                    string src = ResolveImageSrc(soloImg.Groups[2].Value.Trim(), baseDir);
                    body.Append("<div class=\"md-image-block\">")
                        .Append(MakeAnchorHtml(bmId))
                        .Append("<img src=\"").Append(HtmlEscape(src)).Append("\" alt=\"")
                        .Append(HtmlEscape(alt)).Append("\" /></div>\n");
                    i++;
                    continue;
                }

                // Paragraph (accumulate contiguous normal lines)
                StringBuilder para = new StringBuilder();
                while (i < lines.Length)
                {
                    string pl = lines[i];
                    string pt = pl.Trim();
                    if (pt.Length == 0) break;
                    if (Regex.IsMatch(pl, @"^\s*(`{3,}|~{3,})")) break;
                    if (Regex.IsMatch(pl, @"^\s*#{1,6}\s+")) break;
                    if (Regex.IsMatch(pt, @"^([-*_])(\s*\1){2,}$")) break;
                    if (Regex.IsMatch(pl, @"^\s*>")) break;
                    if (Regex.IsMatch(pl, @"^\s*[-*+]\s+")) break;
                    if (Regex.IsMatch(pl, @"^\s*\d+\.\s+")) break;
                    if (Regex.IsMatch(pt, @"^!\[([^\]]*)\]\(([^)]+)\)$")) break;
                    if (i + 1 < lines.Length && IsTableRow(pl) && IsTableSeparator(lines[i + 1])) break;

                    if (para.Length > 0) para.Append("<br />");
                    para.Append(RenderInline(pl, baseDir));
                    i++;
                }
                if (para.Length > 0)
                {
                    body.Append("<p>").Append(para.ToString()).Append("</p>\n");
                }
            }

            result.Html = WrapHtmlDocument(body.ToString(), opt);
            return result;
        }

        private static string NextBookmarkId(ref int counter)
        {
            counter++;
            return counter.ToString("D4", CultureInfo.InvariantCulture);
        }

        private static string MakeAnchorHtml(string bmId)
        {
            return "<a class=\"bm-anchor\" href=\"" + BookmarkUrlPrefix + bmId + "\">.</a>";
        }

        private static bool AllSameChar(string s, char c)
        {
            for (int i = 0; i < s.Length; i++)
                if (s[i] != c) return false;
            return s.Length > 0;
        }

        private static string NormalizeH1WithoutSpace(string md)
        {
            string[] lines = md.Split('\n');
            bool inFence = false;
            for (int i = 0; i < lines.Length; i++)
            {
                if (Regex.IsMatch(lines[i], @"^\s*```"))
                {
                    inFence = !inFence;
                    continue;
                }
                if (!inFence && Regex.IsMatch(lines[i], @"^\s*#(?!#)\S"))
                {
                    lines[i] = Regex.Replace(lines[i], @"^(\s*#)(\S)", "$1 $2");
                }
            }
            return string.Join("\n", lines);
        }

        private static string EnsureBlankLineBeforeH1(string md)
        {
            string[] lines = md.Split('\n');
            List<string> outLines = new List<string>();
            bool skipTopH1 = md.StartsWith("#");
            bool inFence = false;
            for (int i = 0; i < lines.Length; i++)
            {
                string line = lines[i];
                if (Regex.IsMatch(line, @"^\s*```"))
                {
                    inFence = !inFence;
                    outLines.Add(line);
                    continue;
                }
                if (!inFence && Regex.IsMatch(line, @"^\s*#(?!#)\s*\S"))
                {
                    if (skipTopH1 && outLines.Count == 0)
                    {
                        outLines.Add(line);
                        continue;
                    }
                    if (outLines.Count > 0 && outLines[outLines.Count - 1].Trim().Length > 0)
                        outLines.Add("");
                }
                outLines.Add(line);
            }
            return string.Join("\n", outLines.ToArray());
        }

        private static bool IsTableRow(string line)
        {
            return line.IndexOf('|') >= 0;
        }

        private static bool IsTableSeparator(string line)
        {
            string t = line.Trim();
            if (t.IndexOf('-') < 0 || t.IndexOf('|') < 0) return false;
            return Regex.IsMatch(t, @"^\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)+\|?$");
        }

        private static List<string> SplitTableCells(string line)
        {
            string t = line.Trim();
            if (t.StartsWith("|")) t = t.Substring(1);
            if (t.EndsWith("|")) t = t.Substring(0, t.Length - 1);
            string[] parts = t.Split('|');
            List<string> cells = new List<string>();
            for (int i = 0; i < parts.Length; i++) cells.Add(parts[i].Trim());
            return cells;
        }

        private static List<string> ParseTableAligns(string sepLine)
        {
            List<string> cells = SplitTableCells(sepLine);
            List<string> aligns = new List<string>();
            for (int i = 0; i < cells.Count; i++)
            {
                string c = cells[i].Trim();
                bool left = c.StartsWith(":");
                bool right = c.EndsWith(":");
                if (left && right) aligns.Add("center");
                else if (right) aligns.Add("right");
                else if (left) aligns.Add("left");
                else aligns.Add("");
            }
            return aligns;
        }

        private static string StripInlineMarkdown(string text)
        {
            string s = text;
            s = Regex.Replace(s, @"!\[([^\]]*)\]\([^)]+\)", "$1");
            s = Regex.Replace(s, @"\[([^\]]+)\]\([^)]+\)", "$1");
            s = Regex.Replace(s, @"`([^`]+)`", "$1");
            s = Regex.Replace(s, @"\*\*\*(.+?)\*\*\*", "$1");
            s = Regex.Replace(s, @"\*\*(.+?)\*\*", "$1");
            s = Regex.Replace(s, @"__(.+?)__", "$1");
            s = Regex.Replace(s, @"\*(.+?)\*", "$1");
            s = Regex.Replace(s, @"~~(.+?)~~", "$1");
            return s.Trim();
        }

        private static string RenderInline(string text, string baseDir)
        {
            // Protect inline code spans first
            List<string> codeSlots = new List<string>();
            string protectedText = Regex.Replace(text, @"`([^`]+)`", delegate(Match m)
            {
                int idx = codeSlots.Count;
                codeSlots.Add("<code>" + HtmlEscape(m.Groups[1].Value) + "</code>");
                return "\u0001CODE" + idx.ToString(CultureInfo.InvariantCulture) + "\u0002";
            });

            // Protect images and links
            List<string> linkSlots = new List<string>();
            protectedText = Regex.Replace(protectedText, @"!\[([^\]]*)\]\(([^)]+)\)", delegate(Match m)
            {
                int idx = linkSlots.Count;
                string alt = HtmlEscape(m.Groups[1].Value);
                string src = HtmlEscape(ResolveImageSrc(m.Groups[2].Value.Trim(), baseDir));
                linkSlots.Add("<img src=\"" + src + "\" alt=\"" + alt + "\" />");
                return "\u0001LINK" + idx.ToString(CultureInfo.InvariantCulture) + "\u0002";
            });

            protectedText = Regex.Replace(protectedText, @"\[([^\]]+)\]\(([^)]+)\)", delegate(Match m)
            {
                int idx = linkSlots.Count;
                string label = HtmlEscape(m.Groups[1].Value);
                string url = HtmlEscape(m.Groups[2].Value.Trim());
                linkSlots.Add("<a href=\"" + url + "\">" + label + "</a>");
                return "\u0001LINK" + idx.ToString(CultureInfo.InvariantCulture) + "\u0002";
            });

            string escaped = HtmlEscape(protectedText);
            escaped = Regex.Replace(escaped, @"\*\*\*(.+?)\*\*\*", "<strong><em>$1</em></strong>");
            escaped = Regex.Replace(escaped, @"\*\*(.+?)\*\*", "<strong>$1</strong>");
            escaped = Regex.Replace(escaped, @"__(.+?)__", "<strong>$1</strong>");
            escaped = Regex.Replace(escaped, @"~~(.+?)~~", "<del>$1</del>");
            escaped = Regex.Replace(escaped, @"(?<!\*)\*([^\*]+?)\*(?!\*)", "<em>$1</em>");

            for (int i = 0; i < linkSlots.Count; i++)
                escaped = escaped.Replace("\u0001LINK" + i.ToString(CultureInfo.InvariantCulture) + "\u0002", linkSlots[i]);
            for (int i = 0; i < codeSlots.Count; i++)
                escaped = escaped.Replace("\u0001CODE" + i.ToString(CultureInfo.InvariantCulture) + "\u0002", codeSlots[i]);

            return escaped;
        }

        public static string ResolveImageSrc(string rawSrc, string baseDir)
        {
            if (string.IsNullOrEmpty(rawSrc)) return "";
            string s = rawSrc.Trim();
            if (s.StartsWith("<") && s.EndsWith(">")) s = s.Substring(1, s.Length - 2).Trim();
            // Strip optional markdown title: path "title"
            int qIdx = s.IndexOf(" \"");
            if (qIdx > 0) s = s.Substring(0, qIdx).Trim();

            if (s.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                s.StartsWith("https://", StringComparison.OrdinalIgnoreCase) ||
                s.StartsWith("data:", StringComparison.OrdinalIgnoreCase) ||
                s.StartsWith("file://", StringComparison.OrdinalIgnoreCase))
            {
                return s;
            }

            try
            {
                string decoded = Uri.UnescapeDataString(s);
                string combined = Path.IsPathRooted(decoded)
                    ? decoded
                    : Path.Combine(string.IsNullOrEmpty(baseDir) ? Directory.GetCurrentDirectory() : baseDir, decoded.Replace('/', Path.DirectorySeparatorChar));
                string full = Path.GetFullPath(combined);
                return new Uri(full).AbsoluteUri;
            }
            catch
            {
                return s;
            }
        }

        private static string TryRenderMermaidToDataUri(string mermaidCode, string mmdcPath, List<string> logs)
        {
            if (string.IsNullOrEmpty(mmdcPath) || !File.Exists(mmdcPath))
            {
                logs.Add("[Mermaid] mmdc 未設定のためコードブロックとして出力しました。");
                return null;
            }

            string tmpDir = Path.Combine(Path.GetTempPath(), "mdpdf_mmdc_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tmpDir);
            try
            {
                string mmdFile = Path.Combine(tmpDir, "diagram.mmd");
                string pngFile = Path.Combine(tmpDir, "diagram.png");
                File.WriteAllText(mmdFile, mermaidCode, new UTF8Encoding(false));

                ProcessStartInfo psi = new ProcessStartInfo();
                if (mmdcPath.EndsWith(".cmd", StringComparison.OrdinalIgnoreCase) ||
                    mmdcPath.EndsWith(".bat", StringComparison.OrdinalIgnoreCase))
                {
                    psi.FileName = "cmd.exe";
                    psi.Arguments = "/c \"\"" + mmdcPath + "\" -i \"" + mmdFile + "\" -o \"" + pngFile + "\" -b white -s 2\"";
                }
                else
                {
                    psi.FileName = mmdcPath;
                    psi.Arguments = "-i \"" + mmdFile + "\" -o \"" + pngFile + "\" -b white -s 2";
                }
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.RedirectStandardOutput = true;
                psi.RedirectStandardError = true;

                using (Process p = Process.Start(psi))
                {
                    p.WaitForExit(60000);
                    if (p.ExitCode == 0 && File.Exists(pngFile))
                    {
                        byte[] bytes = File.ReadAllBytes(pngFile);
                        return "data:image/png;base64," + Convert.ToBase64String(bytes);
                    }
                    logs.Add("[Mermaid] mmdc 実行失敗 (exit=" + p.ExitCode + ") のためコードブロックとして出力しました。");
                }
            }
            catch (Exception ex)
            {
                logs.Add("[Mermaid] mmdc 呼び出しエラー (" + ex.Message + ") のためコードブロックとして出力しました。");
            }
            finally
            {
                try { Directory.Delete(tmpDir, true); } catch { }
            }
            return null;
        }

        private static string HtmlEscape(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Replace("&", "&amp;")
                    .Replace("<", "&lt;")
                    .Replace(">", "&gt;")
                    .Replace("\"", "&quot;");
        }

        private static string WrapHtmlDocument(string bodyHtml, ConvertOptions opt)
        {
            string paperKey = string.IsNullOrEmpty(opt.PaperSize) ? "A4" : opt.PaperSize;
            string cssPaper;
            if (!CssPaperNames.TryGetValue(paperKey, out cssPaper)) cssPaper = "A4";

            double[] dims;
            if (!PaperDimsMm.TryGetValue(paperKey, out dims)) dims = PaperDimsMm["A4"];
            int imgMaxHeightMm = Math.Max(40, (int)Math.Floor(dims[1] - 18.0));

            string h2Break = (opt.BreakHeading != null && opt.BreakHeading.Equals("h2", StringComparison.OrdinalIgnoreCase))
                ? "page-break-before: always; break-before: page;"
                : "";
            string imgBreakBefore = opt.ImageBreakBefore ? "page-break-before: always; break-before: page;" : "";
            string imgBreakAfter = opt.ImageBreakAfter ? "page-break-after: always; break-after: page;" : "";

            StringBuilder sb = new StringBuilder();
            sb.Append("<!DOCTYPE html>\n<html lang=\"ja\">\n<head>\n<meta charset=\"utf-8\" />\n<style>\n");
            sb.Append("@page { size: ").Append(cssPaper).Append("; margin: 10mm 5mm 5mm 10mm; }\n");
            sb.Append("body { font-family: \"Yu Gothic UI\", \"Meiryo\", \"Noto Sans CJK JP\", \"MS Gothic\", sans-serif; font-size: 10pt; line-height: 1.7; color: #111; margin: 0; padding: 0; }\n");
            sb.Append(".bm-anchor { color: transparent; font-size: 1px; text-decoration: none; position: relative; display: inline-block; width: 1px; height: 1px; overflow: hidden; vertical-align: top; }\n");
            sb.Append("h1 { page-break-before: always; break-before: page; font-size: 14pt; font-weight: bold; margin-top: 0.5em; margin-bottom: 0.4em; border-bottom: 1.5pt solid #333; padding-bottom: 4pt; }\n");
            sb.Append("h1.first-h1 { page-break-before: auto; break-before: auto; }\n");
            sb.Append("h2 { ").Append(h2Break).Append(" font-size: 12pt; font-weight: bold; margin-top: 0.8em; margin-bottom: 0.3em; border-bottom: 0.5pt solid #666; padding-bottom: 3pt; }\n");
            sb.Append("h3 { font-size: 10pt; font-weight: bold; margin-top: 0.4em; margin-bottom: 0.2em; }\n");
            sb.Append("h4, h5, h6 { font-size: 10pt; font-weight: bold; margin-top: 0.35em; margin-bottom: 0.2em; }\n");
            sb.Append("p { margin: 0.3em 0; }\n");
            sb.Append("ul, ol { margin: 0.3em 0 0.3em 1.2em; padding: 0; }\n");
            sb.Append("li { margin: 0.15em 0; }\n");
            sb.Append("blockquote { margin: 0.5em 1em; padding: 0.3em 0.7em; border-left: 3pt solid #aaa; color: #444; font-size: 9pt; }\n");
            sb.Append("table { border-collapse: collapse; width: 100%; font-size: 9pt; margin: 0.5em 0; }\n");
            sb.Append("th, td { border: 0.5pt solid #666; padding: 3pt 5pt; text-align: left; }\n");
            sb.Append("th { background-color: #e8e8e8; font-weight: bold; }\n");
            sb.Append("code, pre { font-family: \"Consolas\", \"Courier New\", monospace; font-size: 8.5pt; background-color: #f5f5f5; padding: 1pt 3pt; }\n");
            sb.Append("pre { padding: 5pt 8pt; margin: 0.4em 0; white-space: pre-wrap; word-break: break-word; border: 0.5pt solid #ddd; }\n");
            sb.Append("hr { border: none; border-top: 0.5pt solid #bbb; margin: 0.6em 0; }\n");
            sb.Append(".md-image-block { margin: 0; padding: 0; ").Append(imgBreakBefore).Append(" ").Append(imgBreakAfter).Append(" page-break-inside: avoid; break-inside: avoid; }\n");
            sb.Append("img { width: auto; height: auto; max-width: 100%; max-height: ").Append(imgMaxHeightMm).Append("mm; display: block; margin: 0 auto; page-break-inside: avoid; break-inside: avoid; }\n");
            sb.Append(".mermaid-diagram-wrapper { ").Append(imgBreakBefore).Append(" ").Append(imgBreakAfter).Append(" margin: 0; padding: 0; }\n");
            sb.Append(".mermaid-diagram-wrapper img { width: 100%; height: auto; display: block; margin: 0; }\n");
            sb.Append(".mermaid-fallback-wrapper { margin: 0.4em 0; }\n");
            sb.Append("</style>\n</head>\n<body>\n");
            sb.Append(bodyHtml);
            sb.Append("</body>\n</html>\n");
            return sb.ToString();
        }
    }
}

namespace MdToPdfTool
{
    public class PdfPostProcessResult
    {
        public int InputPageCount;
        public int OutputPageCount;
        public int BookmarksFound;
        public int DummyAnnotsRemoved;
        public int BlankPagesInserted;
        public int GridW;
        public int GridH;
        public double OutWidthPt;
        public double OutHeightPt;
    }

    internal abstract class PdfObj
    {
        public abstract void WriteTo(MemoryStream ms);
    }

    internal sealed class PdfNull : PdfObj
    {
        public static readonly PdfNull Instance = new PdfNull();
        public override void WriteTo(MemoryStream ms) { WriteAscii(ms, "null"); }
        internal static void WriteAscii(MemoryStream ms, string s)
        {
            byte[] b = Encoding.ASCII.GetBytes(s);
            ms.Write(b, 0, b.Length);
        }
    }

    internal sealed class PdfBool : PdfObj
    {
        public bool Value;
        public PdfBool(bool v) { Value = v; }
        public override void WriteTo(MemoryStream ms) { PdfNull.WriteAscii(ms, Value ? "true" : "false"); }
    }

    internal sealed class PdfInt : PdfObj
    {
        public long Value;
        public PdfInt(long v) { Value = v; }
        public override void WriteTo(MemoryStream ms) { PdfNull.WriteAscii(ms, Value.ToString(CultureInfo.InvariantCulture)); }
    }

    internal sealed class PdfReal : PdfObj
    {
        public double Value;
        public PdfReal(double v) { Value = v; }
        public override void WriteTo(MemoryStream ms) { PdfNull.WriteAscii(ms, Value.ToString("0.####", CultureInfo.InvariantCulture)); }
    }

    internal sealed class PdfName : PdfObj
    {
        public string Name; // without leading '/'
        public PdfName(string n) { Name = n; }
        public override void WriteTo(MemoryStream ms)
        {
            ms.WriteByte((byte)'/');
            byte[] bytes = Encoding.UTF8.GetBytes(Name);
            for (int i = 0; i < bytes.Length; i++)
            {
                byte c = bytes[i];
                if (c < 33 || c > 126 || c == '#' || c == '/' || c == '(' || c == ')' ||
                    c == '<' || c == '>' || c == '[' || c == ']' || c == '{' || c == '}' || c == '%')
                {
                    PdfNull.WriteAscii(ms, "#" + c.ToString("X2", CultureInfo.InvariantCulture));
                }
                else
                {
                    ms.WriteByte(c);
                }
            }
        }
    }

    internal sealed class PdfString : PdfObj
    {
        public byte[] Bytes;
        public bool IsHex;
        public PdfString(byte[] b, bool isHex) { Bytes = b; IsHex = isHex; }

        public string AsAsciiOrUtf8()
        {
            if (Bytes == null || Bytes.Length == 0) return "";
            if (Bytes.Length >= 2 && Bytes[0] == 0xFE && Bytes[1] == 0xFF)
                return Encoding.BigEndianUnicode.GetString(Bytes, 2, Bytes.Length - 2);
            return Encoding.UTF8.GetString(Bytes);
        }

        public static PdfString FromUtf16Be(string text)
        {
            byte[] raw = Encoding.BigEndianUnicode.GetBytes(text ?? "");
            byte[] withBom = new byte[raw.Length + 2];
            withBom[0] = 0xFE;
            withBom[1] = 0xFF;
            Buffer.BlockCopy(raw, 0, withBom, 2, raw.Length);
            return new PdfString(withBom, true);
        }

        public override void WriteTo(MemoryStream ms)
        {
            if (IsHex)
            {
                ms.WriteByte((byte)'<');
                StringBuilder sb = new StringBuilder(Bytes.Length * 2);
                for (int i = 0; i < Bytes.Length; i++)
                    sb.Append(Bytes[i].ToString("X2", CultureInfo.InvariantCulture));
                PdfNull.WriteAscii(ms, sb.ToString());
                ms.WriteByte((byte)'>');
            }
            else
            {
                ms.WriteByte((byte)'(');
                for (int i = 0; i < Bytes.Length; i++)
                {
                    byte b = Bytes[i];
                    if (b == '(' || b == ')' || b == '\\')
                    {
                        ms.WriteByte((byte)'\\');
                        ms.WriteByte(b);
                    }
                    else if (b == '\r')
                    {
                        ms.WriteByte((byte)'\\');
                        ms.WriteByte((byte)'r');
                    }
                    else if (b == '\n')
                    {
                        ms.WriteByte((byte)'\\');
                        ms.WriteByte((byte)'n');
                    }
                    else
                    {
                        ms.WriteByte(b);
                    }
                }
                ms.WriteByte((byte)')');
            }
        }
    }

    internal sealed class PdfRef : PdfObj
    {
        public int ObjNum;
        public int GenNum;
        public PdfRef(int o, int g) { ObjNum = o; GenNum = g; }
        public override void WriteTo(MemoryStream ms)
        {
            PdfNull.WriteAscii(ms, ObjNum.ToString(CultureInfo.InvariantCulture) + " " +
                                   GenNum.ToString(CultureInfo.InvariantCulture) + " R");
        }
    }

    internal sealed class PdfArray : PdfObj
    {
        public List<PdfObj> Items = new List<PdfObj>();
        public override void WriteTo(MemoryStream ms)
        {
            ms.WriteByte((byte)'[');
            for (int i = 0; i < Items.Count; i++)
            {
                if (i > 0) ms.WriteByte((byte)' ');
                Items[i].WriteTo(ms);
            }
            ms.WriteByte((byte)']');
        }
    }

    internal sealed class PdfDict : PdfObj
    {
        public Dictionary<string, PdfObj> Entries = new Dictionary<string, PdfObj>(StringComparer.Ordinal);
        public PdfObj Get(string key)
        {
            PdfObj v;
            return Entries.TryGetValue(key, out v) ? v : null;
        }
        public void Set(string key, PdfObj val) { Entries[key] = val; }
        public void Remove(string key) { Entries.Remove(key); }
        public override void WriteTo(MemoryStream ms)
        {
            PdfNull.WriteAscii(ms, "<<");
            foreach (KeyValuePair<string, PdfObj> kv in Entries)
            {
                new PdfName(kv.Key).WriteTo(ms);
                ms.WriteByte((byte)' ');
                kv.Value.WriteTo(ms);
                ms.WriteByte((byte)'\n');
            }
            PdfNull.WriteAscii(ms, ">>");
        }
    }

    internal sealed class PdfStream : PdfObj
    {
        public PdfDict Dict;
        public byte[] Data;
        public PdfStream(PdfDict dict, byte[] data)
        {
            Dict = dict;
            Data = data ?? new byte[0];
        }
        public override void WriteTo(MemoryStream ms)
        {
            Dict.Set("Length", new PdfInt(Data.Length));
            Dict.WriteTo(ms);
            PdfNull.WriteAscii(ms, "\nstream\n");
            ms.Write(Data, 0, Data.Length);
            PdfNull.WriteAscii(ms, "\nendstream");
        }
    }

    internal sealed class PdfDocumentModel
    {
        private byte[] _raw;
        public Dictionary<int, PdfObj> Objects = new Dictionary<int, PdfObj>();
        public PdfDict Trailer = new PdfDict();
        private Dictionary<int, long> _xrefOffsets = new Dictionary<int, long>();
        private Dictionary<int, int[]> _xrefCompressed = new Dictionary<int, int[]>(); // objNum -> [objStmNum, index]
        private int _nextObjNum = 1;

        public static PdfDocumentModel Load(byte[] bytes)
        {
            PdfDocumentModel doc = new PdfDocumentModel();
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

        public int AddObject(PdfObj obj)
        {
            int id = AllocateObjNum();
            Objects[id] = obj;
            return id;
        }

        public PdfObj Resolve(PdfObj obj)
        {
            int guard = 0;
            while (obj is PdfRef && guard < 16)
            {
                PdfRef r = (PdfRef)obj;
                PdfObj target = GetObject(r.ObjNum);
                if (target == null) return null;
                obj = target;
                guard++;
            }
            return obj;
        }

        public PdfObj GetObject(int objNum)
        {
            PdfObj existing;
            if (Objects.TryGetValue(objNum, out existing)) return existing;

            long offset;
            if (_xrefOffsets.TryGetValue(objNum, out offset))
            {
                PdfObj parsed = ParseIndirectObjectAt((int)offset, objNum);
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
            if (startXrefPos < 0)
                throw new InvalidDataException("PDF startxref が見つかりません。");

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
                    PdfObj trObj = ParseObject(_raw, ref pos);
                    PdfDict tr = trObj as PdfDict;
                    if (tr != null)
                    {
                        if (isPrimary) Trailer = tr;
                        PdfInt prev = tr.Get("Prev") as PdfInt;
                        if (prev != null) ParseXRefAt(prev.Value, visited, false);
                    }
                }
            }
            else
            {
                // PDF 1.5 XRef stream object
                PdfObj obj = ParseIndirectObjectAt(pos, -1);
                PdfStream xstm = obj as PdfStream;
                if (xstm == null)
                    throw new InvalidDataException("PDF XRef テーブル/ストリームの解析に失敗しました。");

                if (isPrimary) Trailer = xstm.Dict;

                byte[] decoded = DecodeStream(xstm);
                PdfArray wArr = xstm.Dict.Get("W") as PdfArray;
                if (wArr == null || wArr.Items.Count < 3)
                    throw new InvalidDataException("PDF XRef ストリームの /W が不正です。");
                int w0 = (int)((PdfInt)wArr.Items[0]).Value;
                int w1 = (int)((PdfInt)wArr.Items[1]).Value;
                int w2 = (int)((PdfInt)wArr.Items[2]).Value;
                int rowSize = w0 + w1 + w2;

                List<int> ranges = new List<int>();
                PdfArray idxArr = xstm.Dict.Get("Index") as PdfArray;
                if (idxArr != null && idxArr.Items.Count >= 2)
                {
                    for (int i = 0; i < idxArr.Items.Count; i++)
                        ranges.Add((int)((PdfInt)idxArr.Items[i]).Value);
                }
                else
                {
                    PdfInt sizeObj = xstm.Dict.Get("Size") as PdfInt;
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

                PdfInt prev = xstm.Dict.Get("Prev") as PdfInt;
                if (prev != null) ParseXRefAt(prev.Value, visited, false);
            }
        }

        private void LoadObjectStream(int stmObjNum)
        {
            PdfObj rawStm = GetObject(stmObjNum);
            PdfStream stm = rawStm as PdfStream;
            if (stm == null) return;
            PdfInt nObj = stm.Dict.Get("N") as PdfInt;
            PdfInt firstObj = stm.Dict.Get("First") as PdfInt;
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
                int objPos = first + offs[i];
                if (objPos >= 0 && objPos < data.Length)
                {
                    PdfObj parsed = ParseObject(data, ref objPos);
                    if (parsed != null && !Objects.ContainsKey(nums[i]))
                        Objects[nums[i]] = parsed;
                }
            }
        }

        private PdfObj ParseIndirectObjectAt(int pos, int expectedObjNum)
        {
            SkipWs(_raw, ref pos);
            ReadIntAt(_raw, ref pos); // objNum
            SkipWs(_raw, ref pos);
            ReadIntAt(_raw, ref pos); // gen
            SkipWs(_raw, ref pos);
            if (!MatchAscii(_raw, pos, "obj")) return null;
            pos += 3;
            SkipWs(_raw, ref pos);

            PdfObj obj = ParseObject(_raw, ref pos);
            SkipWs(_raw, ref pos);
            if (obj is PdfDict && MatchAscii(_raw, pos, "stream"))
            {
                pos += 6;
                if (pos < _raw.Length && _raw[pos] == '\r') pos++;
                if (pos < _raw.Length && _raw[pos] == '\n') pos++;

                PdfDict dict = (PdfDict)obj;
                int streamLen = -1;
                PdfObj lenObj = dict.Get("Length");
                if (lenObj is PdfInt)
                {
                    streamLen = (int)((PdfInt)lenObj).Value;
                }
                else if (lenObj is PdfRef)
                {
                    PdfObj resolvedLen = Resolve(lenObj);
                    if (resolvedLen is PdfInt) streamLen = (int)((PdfInt)resolvedLen).Value;
                }

                byte[] streamBytes;
                if (streamLen >= 0 && pos + streamLen <= _raw.Length)
                {
                    streamBytes = new byte[streamLen];
                    Buffer.BlockCopy(_raw, pos, streamBytes, 0, streamLen);
                }
                else
                {
                    int endPos = FindAsciiFrom(_raw, "endstream", pos);
                    if (endPos < 0) endPos = _raw.Length;
                    while (endPos > pos && (_raw[endPos - 1] == '\n' || _raw[endPos - 1] == '\r')) endPos--;
                    streamBytes = new byte[endPos - pos];
                    Buffer.BlockCopy(_raw, pos, streamBytes, 0, streamBytes.Length);
                }
                return new PdfStream(dict, streamBytes);
            }
            return obj;
        }

        public static byte[] DecodeStream(PdfStream stm)
        {
            if (stm == null || stm.Data == null) return new byte[0];
            PdfObj filterObj = stm.Dict.Get("Filter");
            bool isFlate = false;
            if (filterObj is PdfName && ((PdfName)filterObj).Name == "FlateDecode")
            {
                isFlate = true;
            }
            else if (filterObj is PdfArray)
            {
                PdfArray fa = (PdfArray)filterObj;
                if (fa.Items.Count == 1 && fa.Items[0] is PdfName && ((PdfName)fa.Items[0]).Name == "FlateDecode")
                    isFlate = true;
            }

            if (!isFlate) return stm.Data;

            byte[] raw = stm.Data;
            int offset = 0;
            if (raw.Length >= 2 && (raw[0] & 0x0F) == 8) offset = 2; // skip zlib header
            byte[] inflated;
            using (MemoryStream input = new MemoryStream(raw, offset, raw.Length - offset))
            using (DeflateStream ds = new DeflateStream(input, CompressionMode.Decompress))
            using (MemoryStream output = new MemoryStream())
            {
                byte[] buf = new byte[8192];
                int read;
                while ((read = ds.Read(buf, 0, buf.Length)) > 0)
                    output.Write(buf, 0, read);
                inflated = output.ToArray();
            }

            // Handle PNG predictor if present in /DecodeParms (common in PDF 1.5 XRef streams)
            PdfDict parms = stm.Dict.Get("DecodeParms") as PdfDict;
            if (parms != null)
            {
                PdfInt predObj = parms.Get("Predictor") as PdfInt;
                PdfInt colsObj = parms.Get("Columns") as PdfInt;
                if (predObj != null && predObj.Value >= 10 && colsObj != null && colsObj.Value > 0)
                {
                    int cols = (int)colsObj.Value;
                    int stride = cols + 1;
                    int rows = inflated.Length / stride;
                    byte[] unpred = new byte[rows * cols];
                    byte[] prevRow = new byte[cols];
                    for (int r = 0; r < rows; r++)
                    {
                        byte filterType = inflated[r * stride];
                        for (int c = 0; c < cols; c++)
                        {
                            byte cur = inflated[r * stride + 1 + c];
                            byte left = c > 0 ? unpred[r * cols + c - 1] : (byte)0;
                            byte up = prevRow[c];
                            byte val;
                            if (filterType == 0) val = cur;
                            else if (filterType == 1) val = (byte)((cur + left) & 0xFF);
                            else if (filterType == 2) val = (byte)((cur + up) & 0xFF);
                            else if (filterType == 3) val = (byte)((cur + ((left + up) >> 1)) & 0xFF);
                            else val = (byte)((cur + up) & 0xFF);
                            unpred[r * cols + c] = val;
                        }
                        Buffer.BlockCopy(unpred, r * cols, prevRow, 0, cols);
                    }
                    return unpred;
                }
            }
            return inflated;
        }

        public static byte[] EncodeZlib(byte[] plain)
        {
            using (MemoryStream ms = new MemoryStream())
            {
                ms.WriteByte(0x78);
                ms.WriteByte(0x9C);
                using (DeflateStream ds = new DeflateStream(ms, CompressionMode.Compress, true))
                {
                    ds.Write(plain, 0, plain.Length);
                }
                uint adler = ComputeAdler32(plain);
                ms.WriteByte((byte)((adler >> 24) & 0xFF));
                ms.WriteByte((byte)((adler >> 16) & 0xFF));
                ms.WriteByte((byte)((adler >> 8) & 0xFF));
                ms.WriteByte((byte)(adler & 0xFF));
                return ms.ToArray();
            }
        }

        private static uint ComputeAdler32(byte[] data)
        {
            const uint MOD = 65521;
            uint a = 1, b = 0;
            for (int i = 0; i < data.Length; i++)
            {
                a = (a + data[i]) % MOD;
                b = (b + a) % MOD;
            }
            return (b << 16) | a;
        }

        public byte[] SaveToBytes()
        {
            using (MemoryStream ms = new MemoryStream())
            {
                byte[] header = new byte[] {
                    (byte)'%', (byte)'P', (byte)'D', (byte)'F', (byte)'-', (byte)'1', (byte)'.', (byte)'4', (byte)'\n',
                    (byte)'%', 0xE2, 0xE3, 0xCF, 0xD3, (byte)'\n'
                };
                ms.Write(header, 0, header.Length);

                List<int> sortedIds = new List<int>(Objects.Keys);
                sortedIds.Sort();
                int maxId = sortedIds.Count > 0 ? sortedIds[sortedIds.Count - 1] : 0;

                long[] offsets = new long[maxId + 1];
                bool[] present = new bool[maxId + 1];

                for (int i = 0; i < sortedIds.Count; i++)
                {
                    int id = sortedIds[i];
                    if (id <= 0) continue;
                    offsets[id] = ms.Position;
                    present[id] = true;
                    PdfNull.WriteAscii(ms, id.ToString(CultureInfo.InvariantCulture) + " 0 obj\n");
                    Objects[id].WriteTo(ms);
                    PdfNull.WriteAscii(ms, "\nendobj\n");
                }

                long xrefPos = ms.Position;
                PdfNull.WriteAscii(ms, "xref\n0 " + (maxId + 1).ToString(CultureInfo.InvariantCulture) + "\n");
                PdfNull.WriteAscii(ms, "0000000000 65535 f \n");
                for (int id = 1; id <= maxId; id++)
                {
                    if (present[id])
                        PdfNull.WriteAscii(ms, offsets[id].ToString("D10", CultureInfo.InvariantCulture) + " 00000 n \n");
                    else
                        PdfNull.WriteAscii(ms, "0000000000 65535 f \n");
                }

                PdfDict outTrailer = new PdfDict();
                outTrailer.Set("Size", new PdfInt(maxId + 1));
                PdfObj rootRef = Trailer.Get("Root");
                if (rootRef != null) outTrailer.Set("Root", rootRef);
                PdfObj infoRef = Trailer.Get("Info");
                if (infoRef != null) outTrailer.Set("Info", infoRef);

                PdfNull.WriteAscii(ms, "trailer\n");
                outTrailer.WriteTo(ms);
                PdfNull.WriteAscii(ms, "\nstartxref\n" + xrefPos.ToString(CultureInfo.InvariantCulture) + "\n%%EOF\n");
                return ms.ToArray();
            }
        }

        // ---- Lexer / Recursive-Descent Parser ----
        private static PdfObj ParseObject(byte[] data, ref int pos)
        {
            SkipWs(data, ref pos);
            if (pos >= data.Length) return null;

            byte c = data[pos];
            if (c == '<')
            {
                if (pos + 1 < data.Length && data[pos + 1] == '<')
                    return ParseDict(data, ref pos);
                return ParseHexString(data, ref pos);
            }
            if (c == '(') return ParseLiteralString(data, ref pos);
            if (c == '[') return ParseArray(data, ref pos);
            if (c == '/') return ParseName(data, ref pos);

            if (MatchKeyword(data, pos, "true")) { pos += 4; return new PdfBool(true); }
            if (MatchKeyword(data, pos, "false")) { pos += 5; return new PdfBool(false); }
            if (MatchKeyword(data, pos, "null")) { pos += 4; return PdfNull.Instance; }

            // Number or indirect ref (N G R)
            int start = pos;
            string tok = ReadToken(data, ref pos);
            if (tok.Length == 0) return null;

            long intVal;
            if (long.TryParse(tok, NumberStyles.Integer, CultureInfo.InvariantCulture, out intVal))
            {
                int saved = pos;
                SkipWs(data, ref pos);
                string tok2 = ReadToken(data, ref pos);
                long genVal;
                if (long.TryParse(tok2, NumberStyles.Integer, CultureInfo.InvariantCulture, out genVal))
                {
                    SkipWs(data, ref pos);
                    if (pos < data.Length && data[pos] == 'R' && (pos + 1 >= data.Length || IsDelimiterOrWs(data[pos + 1])))
                    {
                        pos++;
                        return new PdfRef((int)intVal, (int)genVal);
                    }
                }
                pos = saved;
                return new PdfInt(intVal);
            }

            double dblVal;
            if (double.TryParse(tok, NumberStyles.Float, CultureInfo.InvariantCulture, out dblVal))
                return new PdfReal(dblVal);

            pos = start + tok.Length;
            return null;
        }

        private static PdfDict ParseDict(byte[] data, ref int pos)
        {
            pos += 2; // skip <<
            PdfDict d = new PdfDict();
            while (pos < data.Length)
            {
                SkipWs(data, ref pos);
                if (pos + 1 < data.Length && data[pos] == '>' && data[pos + 1] == '>')
                {
                    pos += 2;
                    break;
                }
                PdfObj keyObj = ParseObject(data, ref pos);
                PdfName key = keyObj as PdfName;
                if (key == null) break;
                PdfObj val = ParseObject(data, ref pos);
                if (val == null) break;
                d.Set(key.Name, val);
            }
            return d;
        }

        private static PdfArray ParseArray(byte[] data, ref int pos)
        {
            pos++; // skip [
            PdfArray a = new PdfArray();
            while (pos < data.Length)
            {
                SkipWs(data, ref pos);
                if (pos < data.Length && data[pos] == ']')
                {
                    pos++;
                    break;
                }
                PdfObj item = ParseObject(data, ref pos);
                if (item == null) break;
                a.Items.Add(item);
            }
            return a;
        }

        private static PdfName ParseName(byte[] data, ref int pos)
        {
            pos++; // skip /
            MemoryStream ms = new MemoryStream();
            while (pos < data.Length && !IsDelimiterOrWs(data[pos]))
            {
                if (data[pos] == '#' && pos + 2 < data.Length)
                {
                    int h1 = HexVal(data[pos + 1]);
                    int h2 = HexVal(data[pos + 2]);
                    if (h1 >= 0 && h2 >= 0)
                    {
                        ms.WriteByte((byte)((h1 << 4) | h2));
                        pos += 3;
                        continue;
                    }
                }
                ms.WriteByte(data[pos++]);
            }
            return new PdfName(Encoding.UTF8.GetString(ms.ToArray()));
        }

        private static PdfString ParseLiteralString(byte[] data, ref int pos)
        {
            pos++; // skip (
            MemoryStream ms = new MemoryStream();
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
            return new PdfString(ms.ToArray(), false);
        }

        private static PdfString ParseHexString(byte[] data, ref int pos)
        {
            pos++; // skip <
            MemoryStream ms = new MemoryStream();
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
            return new PdfString(ms.ToArray(), true);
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
                if (b == ' ' || b == '\t' || b == '\r' || b == '\n' || b == 0 || b == 12)
                {
                    pos++;
                }
                else if (b == '%')
                {
                    while (pos < data.Length && data[pos] != '\n' && data[pos] != '\r') pos++;
                }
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
            long.TryParse(tok, NumberStyles.Integer, CultureInfo.InvariantCulture, out v);
            return v;
        }

        private static bool MatchAscii(byte[] data, int pos, string text)
        {
            if (pos < 0 || pos + text.Length > data.Length) return false;
            for (int i = 0; i < text.Length; i++)
                if (data[pos + i] != (byte)text[i]) return false;
            return true;
        }

        private static bool MatchKeyword(byte[] data, int pos, string kw)
        {
            if (!MatchAscii(data, pos, kw)) return false;
            int end = pos + kw.Length;
            return end >= data.Length || IsDelimiterOrWs(data[end]);
        }

        private static int FindLastAscii(byte[] data, string needle)
        {
            for (int i = data.Length - needle.Length; i >= 0; i--)
                if (MatchAscii(data, i, needle)) return i;
            return -1;
        }

        private static int FindAsciiFrom(byte[] data, string needle, int from)
        {
            for (int i = from; i <= data.Length - needle.Length; i++)
                if (MatchAscii(data, i, needle)) return i;
            return -1;
        }

        private static long ReadBigEndian(byte[] buf, int off, int len)
        {
            long v = 0;
            for (int i = 0; i < len; i++) v = (v << 8) | buf[off + i];
            return v;
        }
    }

    public static class PurePdfPostProcessor
    {
        private const double MM_TO_PT = 72.0 / 25.4;

        private static readonly Dictionary<int, int[]> GridDims = new Dictionary<int, int[]>
        {
            { 2, new int[] { 2, 1 } },
            { 4, new int[] { 2, 2 } },
            { 8, new int[] { 4, 2 } },
            { 16, new int[] { 4, 4 } },
            { 32, new int[] { 8, 4 } },
            { 64, new int[] { 8, 8 } },
            { 128, new int[] { 16, 8 } }
        };

        private sealed class PageRecord
        {
            public int ObjNum; // -1 for synthetic blank page
            public PdfDict Dict;
            public double X0, Y0, Width, Height;
            public bool IsBlank;
        }

        private sealed class OutlineNode
        {
            public string Title;
            public bool Bold;
            public BookmarkSpec Spec;
            public List<OutlineNode> Children = new List<OutlineNode>();
            public Dictionary<string, OutlineNode> FolderChildMap = new Dictionary<string, OutlineNode>(StringComparer.OrdinalIgnoreCase);
            public int ObjNum;
        }

        public static PdfPostProcessResult Process(string inputPdfPath, string outputPdfPath, List<BookmarkSpec> bookmarks, ConvertOptions opt)
        {
            if (opt == null) opt = new ConvertOptions();
            if (bookmarks == null) bookmarks = new List<BookmarkSpec>();

            byte[] inputBytes = File.ReadAllBytes(inputPdfPath);
            PdfDocumentModel doc = PdfDocumentModel.Load(inputBytes);

            PdfDict catalog = doc.Resolve(doc.Trailer.Get("Root")) as PdfDict;
            if (catalog == null) throw new InvalidDataException("PDF Catalog (/Root) が見つかりません。");

            PdfRef pagesRef = catalog.Get("Pages") as PdfRef;
            PdfDict pagesRoot = doc.Resolve(pagesRef) as PdfDict;
            if (pagesRoot == null) throw new InvalidDataException("PDF /Pages が見つかりません。");

            List<PageRecord> pages = new List<PageRecord>();
            CollectPages(doc, pagesRoot, pages, new double[] { 0, 0, 595.276, 841.89 });

            PdfPostProcessResult res = new PdfPostProcessResult();
            res.InputPageCount = pages.Count;

            // Map bookmark ID -> spec
            Dictionary<string, BookmarkSpec> bmMap = new Dictionary<string, BookmarkSpec>(StringComparer.Ordinal);
            for (int i = 0; i < bookmarks.Count; i++) bmMap[bookmarks[i].Id] = bookmarks[i];

            // Step A: Extract mdpdf.bm.invalid link annotations & remove dummy annots
            int removedCount = 0;
            for (int pIdx = 0; pIdx < pages.Count; pIdx++)
            {
                PageRecord pr = pages[pIdx];
                PdfObj annotsRaw = pr.Dict.Get("Annots");
                PdfArray annotsArr = doc.Resolve(annotsRaw) as PdfArray;
                if (annotsArr == null) continue;

                List<PdfObj> kept = new List<PdfObj>();
                bool modified = false;
                for (int a = 0; a < annotsArr.Items.Count; a++)
                {
                    PdfObj item = annotsArr.Items[a];
                    PdfDict aDict = doc.Resolve(item) as PdfDict;
                    string bmId = TryExtractBookmarkId(doc, aDict);
                    if (bmId != null)
                    {
                        removedCount++;
                        modified = true;
                        BookmarkSpec spec;
                        if (bmMap.TryGetValue(bmId, out spec) && !spec.Found)
                        {
                            double[] rect = GetRect(doc, aDict.Get("Rect"));
                            spec.PageIndex = pIdx;
                            spec.LeftX = rect != null ? rect[0] : 0.0;
                            spec.TopY = rect != null ? rect[3] : pr.Height;
                            spec.Found = true;
                        }
                        PdfRef actRef = aDict.Get("A") as PdfRef;
                        if (actRef != null) doc.Objects.Remove(actRef.ObjNum);
                        PdfRef itemRef = item as PdfRef;
                        if (itemRef != null) doc.Objects.Remove(itemRef.ObjNum);
                    }
                    else
                    {
                        kept.Add(item);
                    }
                }
                if (modified)
                {
                    if (kept.Count == 0)
                    {
                        pr.Dict.Remove("Annots");
                    }
                    else
                    {
                        PdfArray newArr = new PdfArray();
                        newArr.Items = kept;
                        pr.Dict.Set("Annots", newArr);
                    }
                }
            }
            res.DummyAnnotsRemoved = removedCount;

            List<BookmarkSpec> activeBookmarks = new List<BookmarkSpec>();
            for (int i = 0; i < bookmarks.Count; i++)
            {
                if (bookmarks[i].Found) activeBookmarks.Add(bookmarks[i]);
            }
            res.BookmarksFound = activeBookmarks.Count;

            int cols = opt.Columns;
            if (!GridDims.ContainsKey(cols)) cols = 1;

            // Step B: Section Break Padding (when columns > 1 && sectionBreak)
            if (cols > 1 && opt.SectionBreak && pages.Count > 0)
            {
                List<int> h1Pages = new List<int>();
                HashSet<int> seenH1 = new HashSet<int>();
                for (int i = 0; i < activeBookmarks.Count; i++)
                {
                    if (activeBookmarks[i].Level == 1 && !seenH1.Contains(activeBookmarks[i].PageIndex))
                    {
                        seenH1.Add(activeBookmarks[i].PageIndex);
                        h1Pages.Add(activeBookmarks[i].PageIndex);
                    }
                }
                h1Pages.Sort();

                Dictionary<int, int> insertMap = new Dictionary<int, int>();
                int cumulative = 0;
                for (int i = 0; i < h1Pages.Count; i++)
                {
                    int origIdx = h1Pages[i];
                    int adjusted = origIdx + cumulative;
                    int rem = adjusted % cols;
                    if (rem != 0)
                    {
                        int numBlank = cols - rem;
                        insertMap[origIdx] = numBlank;
                        cumulative += numBlank;
                    }
                }

                if (insertMap.Count > 0)
                {
                    List<PageRecord> padded = new List<PageRecord>();
                    double bw = pages[0].Width;
                    double bh = pages[0].Height;
                    for (int srcIdx = 0; srcIdx < pages.Count; srcIdx++)
                    {
                        int blanks;
                        if (insertMap.TryGetValue(srcIdx, out blanks))
                        {
                            for (int b = 0; b < blanks; b++)
                            {
                                PageRecord blank = new PageRecord();
                                blank.ObjNum = -1;
                                blank.IsBlank = true;
                                blank.X0 = 0;
                                blank.Y0 = 0;
                                blank.Width = bw;
                                blank.Height = bh;
                                padded.Add(blank);
                                res.BlankPagesInserted++;
                            }
                        }
                        padded.Add(pages[srcIdx]);
                    }
                    pages = padded;

                    for (int i = 0; i < activeBookmarks.Count; i++)
                    {
                        int orig = activeBookmarks[i].PageIndex;
                        int shift = 0;
                        foreach (KeyValuePair<int, int> kv in insertMap)
                            if (orig >= kv.Key) shift += kv.Value;
                        activeBookmarks[i].PageIndex = orig + shift;
                    }
                }
            }

            List<int> finalPageObjNums = new List<int>();

            // Step C: N-up Tiling or 1-up
            if (cols > 1 && pages.Count > 0)
            {
                double srcW = pages[0].Width;
                double srcH = pages[0].Height;

                double baseOutW = srcW;
                double baseOutH = srcH;
                if (!string.IsNullOrEmpty(opt.TilePaperSize))
                {
                    double[] dimsMm;
                    if (MarkdownHtmlBuilder.PaperDimsMm.TryGetValue(opt.TilePaperSize, out dimsMm))
                    {
                        baseOutW = dimsMm[0] * MM_TO_PT;
                        baseOutH = dimsMm[1] * MM_TO_PT;
                    }
                }

                // Choose (gridW, gridH, outW, outH) maximizing tile scale across portrait/landscape & grid transpose
                int[] baseGrid = GridDims[cols];
                int bestGw = baseGrid[0], bestGh = baseGrid[1];
                double bestOutW = baseOutW, bestOutH = baseOutH;
                double bestScale = -1.0;

                double[][] outCandidates = new double[][] {
                    new double[] { baseOutW, baseOutH },
                    new double[] { baseOutH, baseOutW }
                };
                int[][] gridCandidates = new int[][] {
                    new int[] { baseGrid[0], baseGrid[1] },
                    new int[] { baseGrid[1], baseGrid[0] }
                };

                for (int oc = 0; oc < outCandidates.Length; oc++)
                {
                    double cw = outCandidates[oc][0];
                    double ch = outCandidates[oc][1];
                    for (int gc = 0; gc < gridCandidates.Length; gc++)
                    {
                        int gw = gridCandidates[gc][0];
                        int gh = gridCandidates[gc][1];
                        double sc = Math.Min((cw / gw) / srcW, (ch / gh) / srcH);
                        if (sc > bestScale + 1e-6)
                        {
                            bestScale = sc;
                            bestGw = gw;
                            bestGh = gh;
                            bestOutW = cw;
                            bestOutH = ch;
                        }
                    }
                }

                res.GridW = bestGw;
                res.GridH = bestGh;
                res.OutWidthPt = bestOutW;
                res.OutHeightPt = bestOutH;

                double tileW = bestOutW / bestGw;
                double tileH = bestOutH / bestGh;

                // New /Pages root
                int newPagesRootId = doc.AllocateObjNum();
                PdfArray kidsArray = new PdfArray();

                // Map source pageIndex -> { outPageIdx, tx, ty, scale, srcX0, srcY0 }
                Dictionary<int, double[]> remap = new Dictionary<int, double[]>();

                int totalOutPages = (pages.Count + cols - 1) / cols;
                for (int outIdx = 0; outIdx < totalOutPages; outIdx++)
                {
                    StringBuilder contentSb = new StringBuilder();
                    PdfDict xobjDict = new PdfDict();

                    for (int slot = 0; slot < cols; slot++)
                    {
                        int srcIdx = outIdx * cols + slot;
                        if (srcIdx >= pages.Count) break;
                        PageRecord pr = pages[srcIdx];

                        int row = slot / bestGw;
                        int col = slot % bestGw;
                        double cellLeft = col * tileW;
                        double cellBottom = bestOutH - (row + 1) * tileH;

                        double scale = Math.Min(tileW / pr.Width, tileH / pr.Height);
                        double tx = cellLeft + (tileW - pr.Width * scale) / 2.0;
                        double ty = cellBottom + (tileH - pr.Height * scale) / 2.0;

                        remap[srcIdx] = new double[] { outIdx, tx, ty, scale, pr.X0, pr.Y0 };

                        if (!pr.IsBlank)
                        {
                            int formId = CreateFormXObjectFromPage(doc, pr);
                            string xName = "P" + slot.ToString(CultureInfo.InvariantCulture);
                            xobjDict.Set(xName, new PdfRef(formId, 0));

                            double drawTx = tx - pr.X0 * scale;
                            double drawTy = ty - pr.Y0 * scale;
                            contentSb.Append("q ")
                                .Append(Fmt(scale)).Append(" 0 0 ").Append(Fmt(scale)).Append(" ")
                                .Append(Fmt(drawTx)).Append(" ").Append(Fmt(drawTy)).Append(" cm /")
                                .Append(xName).Append(" Do Q\n");
                        }
                    }

                    // Draw thin gray tile divider lines
                    contentSb.Append("q 0.5 0.5 0.5 RG 0.5 w\n");
                    for (int c = 1; c < bestGw; c++)
                    {
                        double lx = c * tileW;
                        contentSb.Append(Fmt(lx)).Append(" 0 m ").Append(Fmt(lx)).Append(" ").Append(Fmt(bestOutH)).Append(" l S\n");
                    }
                    for (int r = 1; r < bestGh; r++)
                    {
                        double ly = r * tileH;
                        contentSb.Append("0 ").Append(Fmt(ly)).Append(" m ").Append(Fmt(bestOutW)).Append(" ").Append(Fmt(ly)).Append(" l S\n");
                    }
                    contentSb.Append("Q\n");

                    byte[] plainCmd = Encoding.ASCII.GetBytes(contentSb.ToString());
                    byte[] zCmd = PdfDocumentModel.EncodeZlib(plainCmd);
                    PdfDict cDict = new PdfDict();
                    cDict.Set("Filter", new PdfName("FlateDecode"));
                    int contentId = doc.AddObject(new PdfStream(cDict, zCmd));

                    PdfDict resDict = new PdfDict();
                    resDict.Set("XObject", xobjDict);

                    PdfArray mb = new PdfArray();
                    mb.Items.Add(new PdfInt(0));
                    mb.Items.Add(new PdfInt(0));
                    mb.Items.Add(new PdfReal(bestOutW));
                    mb.Items.Add(new PdfReal(bestOutH));

                    PdfDict outPage = new PdfDict();
                    outPage.Set("Type", new PdfName("Page"));
                    outPage.Set("Parent", new PdfRef(newPagesRootId, 0));
                    outPage.Set("MediaBox", mb);
                    outPage.Set("Resources", resDict);
                    outPage.Set("Contents", new PdfRef(contentId, 0));

                    int outPageId = doc.AddObject(outPage);
                    finalPageObjNums.Add(outPageId);
                    kidsArray.Items.Add(new PdfRef(outPageId, 0));
                }

                PdfDict newPagesRoot = new PdfDict();
                newPagesRoot.Set("Type", new PdfName("Pages"));
                newPagesRoot.Set("Kids", kidsArray);
                newPagesRoot.Set("Count", new PdfInt(finalPageObjNums.Count));
                doc.Objects[newPagesRootId] = newPagesRoot;
                catalog.Set("Pages", new PdfRef(newPagesRootId, 0));

                // Remap bookmarks to tiled output pages & coordinates
                for (int i = 0; i < activeBookmarks.Count; i++)
                {
                    BookmarkSpec bm = activeBookmarks[i];
                    double[] rm;
                    if (remap.TryGetValue(bm.PageIndex, out rm))
                    {
                        bm.PageIndex = (int)rm[0];
                        double tx = rm[1];
                        double ty = rm[2];
                        double sc = rm[3];
                        double srcY0 = rm[5];
                        bm.LeftX = opt.HasBookmarkX ? (opt.BookmarkXMm * MM_TO_PT) : tx;
                        bm.TopY = ty + (bm.TopY - srcY0) * sc;
                    }
                }
            }
            else
            {
                res.GridW = 1;
                res.GridH = 1;
                if (pages.Count > 0)
                {
                    res.OutWidthPt = pages[0].Width;
                    res.OutHeightPt = pages[0].Height;
                }
                for (int i = 0; i < pages.Count; i++)
                    finalPageObjNums.Add(pages[i].ObjNum);

                for (int i = 0; i < activeBookmarks.Count; i++)
                {
                    BookmarkSpec bm = activeBookmarks[i];
                    bm.LeftX = opt.HasBookmarkX ? (opt.BookmarkXMm * MM_TO_PT) : 0.0;
                }
            }

            res.OutputPageCount = finalPageObjNums.Count;

            // Step D: Build UTF-16BE /Outlines tree (2-level or arbitrary-depth folder hierarchy, positive /Count)
            if (activeBookmarks.Count > 0 && finalPageObjNums.Count > 0)
            {
                BuildOutlines(doc, catalog, activeBookmarks, finalPageObjNums, opt.FolderHierarchyBookmarks);
            }
            else
            {
                catalog.Remove("Outlines");
            }

            byte[] outBytes = doc.SaveToBytes();
            string parentDir = Path.GetDirectoryName(Path.GetFullPath(outputPdfPath));
            if (!string.IsNullOrEmpty(parentDir) && !Directory.Exists(parentDir))
                Directory.CreateDirectory(parentDir);
            File.WriteAllBytes(outputPdfPath, outBytes);

            return res;
        }

        private static int CreateFormXObjectFromPage(PdfDocumentModel doc, PageRecord pr)
        {
            MemoryStream combined = new MemoryStream();
            PdfObj contentsObj = pr.Dict.Get("Contents");
            PdfObj resolvedContents = doc.Resolve(contentsObj);
            if (resolvedContents is PdfStream)
            {
                byte[] dec = PdfDocumentModel.DecodeStream((PdfStream)resolvedContents);
                combined.Write(dec, 0, dec.Length);
            }
            else if (resolvedContents is PdfArray)
            {
                PdfArray arr = (PdfArray)resolvedContents;
                for (int i = 0; i < arr.Items.Count; i++)
                {
                    PdfStream s = doc.Resolve(arr.Items[i]) as PdfStream;
                    if (s != null)
                    {
                        byte[] dec = PdfDocumentModel.DecodeStream(s);
                        if (combined.Length > 0) combined.WriteByte((byte)'\n');
                        combined.Write(dec, 0, dec.Length);
                    }
                }
            }

            byte[] zBytes = PdfDocumentModel.EncodeZlib(combined.ToArray());
            PdfArray bbox = new PdfArray();
            bbox.Items.Add(new PdfReal(pr.X0));
            bbox.Items.Add(new PdfReal(pr.Y0));
            bbox.Items.Add(new PdfReal(pr.X0 + pr.Width));
            bbox.Items.Add(new PdfReal(pr.Y0 + pr.Height));

            PdfDict formDict = new PdfDict();
            formDict.Set("Type", new PdfName("XObject"));
            formDict.Set("Subtype", new PdfName("Form"));
            formDict.Set("FormType", new PdfInt(1));
            formDict.Set("BBox", bbox);
            PdfObj pageRes = pr.Dict.Get("Resources");
            if (pageRes != null) formDict.Set("Resources", pageRes);
            else formDict.Set("Resources", new PdfDict());
            formDict.Set("Filter", new PdfName("FlateDecode"));

            return doc.AddObject(new PdfStream(formDict, zBytes));
        }

        private static void BuildOutlines(PdfDocumentModel doc, PdfDict catalog, List<BookmarkSpec> bms, List<int> pageObjNums, bool folderHierarchy)
        {
            bool useFolderTree = false;
            if (folderHierarchy)
            {
                for (int i = 0; i < bms.Count; i++)
                {
                    if (bms[i].Level == 1 && !string.IsNullOrEmpty(bms[i].Title) && bms[i].Title.IndexOf('\\') >= 0)
                    {
                        useFolderTree = true;
                        break;
                    }
                }
            }

            List<OutlineNode> roots = new List<OutlineNode>();

            if (!useFolderTree)
            {
                OutlineNode currentH1 = null;
                for (int i = 0; i < bms.Count; i++)
                {
                    OutlineNode node = new OutlineNode();
                    node.Title = bms[i].Title;
                    node.Bold = (bms[i].Level == 1);
                    node.Spec = bms[i];
                    if (bms[i].Level == 1)
                    {
                        roots.Add(node);
                        currentH1 = node;
                    }
                    else
                    {
                        if (currentH1 != null) currentH1.Children.Add(node);
                        else roots.Add(node);
                    }
                }
            }
            else
            {
                Dictionary<string, OutlineNode> rootFolderMap = new Dictionary<string, OutlineNode>(StringComparer.OrdinalIgnoreCase);
                OutlineNode currentFileNode = null;

                for (int i = 0; i < bms.Count; i++)
                {
                    BookmarkSpec bm = bms[i];
                    if (bm.Level == 1)
                    {
                        string title = bm.Title ?? "";
                        string[] parts = title.Split(new char[] { '\\' }, StringSplitOptions.RemoveEmptyEntries);
                        if (parts.Length <= 1)
                        {
                            OutlineNode fileNode = new OutlineNode();
                            fileNode.Title = parts.Length == 1 ? parts[0] : title;
                            fileNode.Bold = true;
                            fileNode.Spec = bm;
                            roots.Add(fileNode);
                            currentFileNode = fileNode;
                        }
                        else
                        {
                            OutlineNode parentFolder = null;
                            for (int seg = 0; seg < parts.Length - 1; seg++)
                            {
                                string folderName = parts[seg];
                                Dictionary<string, OutlineNode> map = (parentFolder == null) ? rootFolderMap : parentFolder.FolderChildMap;
                                List<OutlineNode> targetList = (parentFolder == null) ? roots : parentFolder.Children;

                                OutlineNode folderNode;
                                if (!map.TryGetValue(folderName, out folderNode))
                                {
                                    folderNode = new OutlineNode();
                                    folderNode.Title = folderName;
                                    folderNode.Bold = true;
                                    folderNode.Spec = bm; // points to first file inside this folder
                                    targetList.Add(folderNode);
                                    map[folderName] = folderNode;
                                }
                                parentFolder = folderNode;
                            }

                            OutlineNode fileNode = new OutlineNode();
                            fileNode.Title = parts[parts.Length - 1];
                            fileNode.Bold = false;
                            fileNode.Spec = bm;
                            parentFolder.Children.Add(fileNode);
                            currentFileNode = fileNode;
                        }
                    }
                    else
                    {
                        OutlineNode child = new OutlineNode();
                        child.Title = bm.Title;
                        child.Bold = false;
                        child.Spec = bm;
                        if (currentFileNode != null) currentFileNode.Children.Add(child);
                        else roots.Add(child);
                    }
                }
            }

            if (roots.Count == 0)
            {
                catalog.Remove("Outlines");
                return;
            }

            int outlinesId = doc.AllocateObjNum();
            AllocateOutlineIds(doc, roots);

            int totalVisible = 0;
            for (int i = 0; i < roots.Count; i++)
            {
                totalVisible += 1 + CountDescendants(roots[i]);
                WriteOutlineNode(doc, roots, i, outlinesId, pageObjNums);
            }

            PdfDict outlinesDict = new PdfDict();
            outlinesDict.Set("Type", new PdfName("Outlines"));
            outlinesDict.Set("First", new PdfRef(roots[0].ObjNum, 0));
            outlinesDict.Set("Last", new PdfRef(roots[roots.Count - 1].ObjNum, 0));
            outlinesDict.Set("Count", new PdfInt(totalVisible));
            doc.Objects[outlinesId] = outlinesDict;

            catalog.Set("Outlines", new PdfRef(outlinesId, 0));
            catalog.Set("PageMode", new PdfName("UseOutlines"));
        }

        private static int CountDescendants(OutlineNode node)
        {
            int total = 0;
            for (int i = 0; i < node.Children.Count; i++)
            {
                total += 1 + CountDescendants(node.Children[i]);
            }
            return total;
        }

        private static void AllocateOutlineIds(PdfDocumentModel doc, List<OutlineNode> nodes)
        {
            for (int i = 0; i < nodes.Count; i++)
            {
                nodes[i].ObjNum = doc.AllocateObjNum();
                if (nodes[i].Children.Count > 0) AllocateOutlineIds(doc, nodes[i].Children);
            }
        }

        private static void WriteOutlineNode(PdfDocumentModel doc, List<OutlineNode> siblings, int idx, int parentId, List<int> pageObjNums)
        {
            OutlineNode node = siblings[idx];
            PdfDict d = new PdfDict();
            d.Set("Title", PdfString.FromUtf16Be(node.Title ?? ""));
            d.Set("Parent", new PdfRef(parentId, 0));
            if (idx > 0) d.Set("Prev", new PdfRef(siblings[idx - 1].ObjNum, 0));
            if (idx + 1 < siblings.Count) d.Set("Next", new PdfRef(siblings[idx + 1].ObjNum, 0));

            int pIdx = node.Spec.PageIndex;
            if (pIdx < 0) pIdx = 0;
            if (pIdx >= pageObjNums.Count) pIdx = pageObjNums.Count - 1;

            PdfArray dest = new PdfArray();
            dest.Items.Add(new PdfRef(pageObjNums[pIdx], 0));
            dest.Items.Add(new PdfName("XYZ"));
            dest.Items.Add(new PdfReal(node.Spec.LeftX));
            dest.Items.Add(new PdfReal(node.Spec.TopY));
            dest.Items.Add(new PdfInt(0)); // zoom 0 = inherit
            d.Set("Dest", dest);

            if (node.Bold)
                d.Set("F", new PdfInt(2)); // Bold for H1 / folders

            if (node.Children.Count > 0)
            {
                d.Set("First", new PdfRef(node.Children[0].ObjNum, 0));
                d.Set("Last", new PdfRef(node.Children[node.Children.Count - 1].ObjNum, 0));
                d.Set("Count", new PdfInt(CountDescendants(node))); // Positive = expanded by default
                for (int c = 0; c < node.Children.Count; c++)
                    WriteOutlineNode(doc, node.Children, c, node.ObjNum, pageObjNums);
            }

            doc.Objects[node.ObjNum] = d;
        }

        private static void CollectPages(PdfDocumentModel doc, PdfDict node, List<PageRecord> list, double[] inheritedMb)
        {
            double[] mb = GetRect(doc, node.Get("MediaBox")) ?? inheritedMb;
            PdfName type = doc.Resolve(node.Get("Type")) as PdfName;
            if (type != null && type.Name == "Page")
            {
                PageRecord pr = new PageRecord();
                pr.ObjNum = FindObjNumForDict(doc, node);
                pr.Dict = node;
                pr.X0 = mb[0];
                pr.Y0 = mb[1];
                pr.Width = mb[2] - mb[0];
                pr.Height = mb[3] - mb[1];
                list.Add(pr);
                return;
            }

            PdfArray kids = doc.Resolve(node.Get("Kids")) as PdfArray;
            if (kids == null) return;
            for (int i = 0; i < kids.Items.Count; i++)
            {
                PdfRef kr = kids.Items[i] as PdfRef;
                PdfDict kd = doc.Resolve(kids.Items[i]) as PdfDict;
                if (kd == null) continue;
                PdfName kt = doc.Resolve(kd.Get("Type")) as PdfName;
                if (kt != null && kt.Name == "Page")
                {
                    double[] pmb = GetRect(doc, kd.Get("MediaBox")) ?? mb;
                    PageRecord pr = new PageRecord();
                    pr.ObjNum = kr != null ? kr.ObjNum : FindObjNumForDict(doc, kd);
                    pr.Dict = kd;
                    pr.X0 = pmb[0];
                    pr.Y0 = pmb[1];
                    pr.Width = pmb[2] - pmb[0];
                    pr.Height = pmb[3] - pmb[1];
                    list.Add(pr);
                }
                else
                {
                    CollectPages(doc, kd, list, mb);
                }
            }
        }

        private static int FindObjNumForDict(PdfDocumentModel doc, PdfDict target)
        {
            foreach (KeyValuePair<int, PdfObj> kv in doc.Objects)
                if (object.ReferenceEquals(kv.Value, target)) return kv.Key;
            return -1;
        }

        private static string TryExtractBookmarkId(PdfDocumentModel doc, PdfDict annot)
        {
            if (annot == null) return null;
            PdfName sub = doc.Resolve(annot.Get("Subtype")) as PdfName;
            if (sub == null || sub.Name != "Link") return null;
            PdfDict action = doc.Resolve(annot.Get("A")) as PdfDict;
            if (action == null) return null;
            PdfString uriObj = doc.Resolve(action.Get("URI")) as PdfString;
            if (uriObj == null) return null;
            string uri = uriObj.AsAsciiOrUtf8();
            if (uri.StartsWith(MarkdownHtmlBuilder.BookmarkUrlPrefix, StringComparison.OrdinalIgnoreCase))
                return uri.Substring(MarkdownHtmlBuilder.BookmarkUrlPrefix.Length).Trim();
            return null;
        }

        private static double[] GetRect(PdfDocumentModel doc, PdfObj obj)
        {
            PdfArray arr = doc.Resolve(obj) as PdfArray;
            if (arr == null || arr.Items.Count < 4) return null;
            double[] r = new double[4];
            for (int i = 0; i < 4; i++)
            {
                PdfObj it = doc.Resolve(arr.Items[i]);
                if (it is PdfInt) r[i] = ((PdfInt)it).Value;
                else if (it is PdfReal) r[i] = ((PdfReal)it).Value;
                else return null;
            }
            return r;
        }

        private static string Fmt(double v)
        {
            return v.ToString("0.####", CultureInfo.InvariantCulture);
        }
    }
}

'@

if (-not ('MdToPdfTool.PurePdfPostProcessor' -as [type])) {
    Add-Type -TypeDefinition $script:MdToPdfCsSource -Language CSharp
}

# ==============================================================================
# Helper Functions
# ==============================================================================
function Find-BrowserExecutable {
    [CmdletBinding()]
    param()

    $candidates = @(
        'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe',
        'C:\Program Files\Microsoft\Edge\Application\msedge.exe',
        'C:\Program Files\Google\Chrome\Application\chrome.exe',
        'C:\Program Files (x86)\Google\Chrome\Application\chrome.exe'
    )

    foreach ($p in $candidates) {
        if (Test-Path -LiteralPath $p) {
            return $p
        }
    }

    $regKeys = @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe',
        'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe',
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe',
        'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe'
    )
    foreach ($rk in $regKeys) {
        try {
            if (Test-Path $rk) {
                $val = (Get-ItemProperty -Path $rk -ErrorAction SilentlyContinue).'(default)'
                if ($val -and (Test-Path -LiteralPath $val)) {
                    return $val
                }
            }
        } catch {
            # ignore registry read errors
        }
    }

    foreach ($cmdName in @('msedge.exe', 'msedge', 'chrome.exe', 'chrome', 'google-chrome', 'chromium')) {
        $cmd = Get-Command $cmdName -ErrorAction SilentlyContinue
        if ($cmd -and $cmd.Source) {
            return $cmd.Source
        }
    }

    return ''
}

function Find-MmdcExecutable {
    [CmdletBinding()]
    param()

    foreach ($cmdName in @('mmdc.cmd', 'mmdc')) {
        $cmd = Get-Command $cmdName -ErrorAction SilentlyContinue
        if ($cmd -and $cmd.Source) {
            return $cmd.Source
        }
    }

    if ($env:APPDATA) {
        $npmMmdc = Join-Path $env:APPDATA 'npm\mmdc.cmd'
        if (Test-Path -LiteralPath $npmMmdc) {
            return $npmMmdc
        }
    }

    return ''
}

function Load-GuiSettings {
    [CmdletBinding()]
    param()

    $defaults = @{
        InputMd          = ''
        OutputPdf        = ''
        BrowserPath      = (Find-BrowserExecutable)
        MmdcPath         = (Find-MmdcExecutable)
        PaperSize        = 'A4'
        BreakHeading     = 'h1'
        ImageBreakBefore = $true
        ImageBreakAfter  = $true
        Columns          = 1
        TilePaperSize    = ''
        SectionBreak     = $false
        BookmarkXMm      = ''
        FolderHierarchyBookmarks = $true
        ImageInputDir            = ''
        ImageOutputMd            = ''
        AutoPdfAfterImg          = $false
        MergeInputDir            = ''
        MergeOutputMd            = ''
        MergeShiftHeadings       = $true
        MergeRebaseImages        = $true
        AutoPdfAfterMerge        = $false
    }

    if (Test-Path -LiteralPath $script:SettingsPath) {
        try {
            $json = Get-Content -LiteralPath $script:SettingsPath -Raw -Encoding UTF8
            $obj = $json | ConvertFrom-Json
            foreach ($k in @($defaults.Keys)) {
                $prop = $obj.PSObject.Properties[$k]
                if ($null -ne $prop -and $null -ne $prop.Value) {
                    $defaults[$k] = $prop.Value
                }
            }
            if ([string]::IsNullOrWhiteSpace($defaults['BrowserPath']) -or (-not (Test-Path -LiteralPath $defaults['BrowserPath']))) {
                $defaults['BrowserPath'] = Find-BrowserExecutable
            }
        } catch {
            # fallback to defaults
        }
    }

    return $defaults
}

function Save-GuiSettings {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$Settings
    )

    try {
        $json = $Settings | ConvertTo-Json -Depth 4
        $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
        [System.IO.File]::WriteAllText($script:SettingsPath, $json, $utf8NoBom)
    } catch {
        # ignore settings write failure
    }
}

function Invoke-GenerateImageMarkdown {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$InputDir,
        [Parameter(Mandatory = $true)]
        [string]$OutputMd
    )

    $res = [MdToPdfTool.ImageMarkdownGenerator]::Generate($InputDir, $OutputMd)
    return [PSCustomObject]@{
        OutputPath  = $res.OutputPath
        ImageCount  = $res.ImageCount
        FolderCount = $res.FolderCount
        Markdown    = $res.Markdown
    }
}

function Invoke-MergeMarkdownFolder {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$InputDir,
        [Parameter(Mandatory = $true)]
        [string]$OutputMd,
        [bool]$ShiftInternalHeadings = $true,
        [bool]$RebaseRelativeImages = $true
    )

    $res = [MdToPdfTool.MarkdownFolderMerger]::Merge($InputDir, $OutputMd, $ShiftInternalHeadings, $RebaseRelativeImages)
    return [PSCustomObject]@{
        OutputPath  = $res.OutputPath
        FileCount   = $res.FileCount
        FolderCount = $res.FolderCount
        Files       = @($res.Files)
        Markdown    = $res.Markdown
    }
}

function Invoke-MdToPdfConvert {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$InputMd,
        [Parameter(Mandatory = $true)]
        [string]$OutputPdf,
        [string]$BrowserPath = '',
        [string]$MmdcPath = '',
        [string]$PaperSize = 'A4',
        [string]$BreakHeading = 'h1',
        [bool]$ImageBreakBefore = $true,
        [bool]$ImageBreakAfter = $true,
        [int]$Columns = 1,
        [string]$TilePaperSize = '',
        [bool]$SectionBreak = $false,
        [string]$BookmarkXMm = '',
        [bool]$FolderHierarchyBookmarks = $true,
        [scriptblock]$LogCallback = $null,
        [hashtable]$CancelState = $null
    )

    $writeLog = {
        param([string]$msg)
        if ($null -ne $LogCallback) {
            & $LogCallback $msg
        }
    }

    if (-not (Test-Path -LiteralPath $InputMd)) {
        throw "入力 Markdown ファイルが見つかりません: $InputMd"
    }
    if ([string]::IsNullOrWhiteSpace($BrowserPath)) {
        $BrowserPath = Find-BrowserExecutable
    }
    if ([string]::IsNullOrWhiteSpace($BrowserPath) -or (-not (Test-Path -LiteralPath $BrowserPath))) {
        throw "Microsoft Edge または Chrome の実行ファイルが見つかりません。パスを指定してください。"
    }

    $inFull = [System.IO.Path]::GetFullPath($InputMd)
    $outFull = [System.IO.Path]::GetFullPath($OutputPdf)
    $baseDir = [System.IO.Path]::GetDirectoryName($inFull)

    $opt = New-Object MdToPdfTool.ConvertOptions
    $opt.PaperSize = $PaperSize
    $opt.BreakHeading = $BreakHeading
    $opt.ImageBreakBefore = $ImageBreakBefore
    $opt.ImageBreakAfter = $ImageBreakAfter
    $opt.Columns = $Columns
    $opt.TilePaperSize = if ($TilePaperSize -eq '入力用紙と同じ') { '' } else { $TilePaperSize }
    $opt.SectionBreak = $SectionBreak
    $opt.MmdcPath = $MmdcPath
    $opt.FolderHierarchyBookmarks = $FolderHierarchyBookmarks

    if (-not [string]::IsNullOrWhiteSpace($BookmarkXMm)) {
        $parsedX = 0.0
        if ([double]::TryParse($BookmarkXMm.Trim(), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$parsedX)) {
            $opt.HasBookmarkX = $true
            $opt.BookmarkXMm = $parsedX
        } else {
            throw "しおりジャンプ先 X 座標 (mm) は数値で入力してください: $BookmarkXMm"
        }
    }

    & $writeLog "1/3 Markdown を解析し HTML を生成しています..."
    $mdText = [System.IO.File]::ReadAllText($inFull, [System.Text.Encoding]::UTF8)
    $htmlRes = [MdToPdfTool.MarkdownHtmlBuilder]::Build($mdText, $baseDir, $opt)
    foreach ($lg in $htmlRes.Logs) {
        & $writeLog $lg
    }
    & $writeLog ("しおり候補: {0} 件" -f $htmlRes.Bookmarks.Count)

    $tmpDir = Join-Path ([System.IO.Path]::GetTempPath()) ('mdpdf_tmp_' + [Guid]::NewGuid().ToString('N'))
    [System.IO.Directory]::CreateDirectory($tmpDir) | Out-Null

    try {
        $tmpHtml = Join-Path $tmpDir 'input.html'
        $tmpRawPdf = Join-Path $tmpDir 'raw.pdf'
        $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
        [System.IO.File]::WriteAllText($tmpHtml, $htmlRes.Html, $utf8NoBom)

        $htmlUri = ([System.Uri]$tmpHtml).AbsoluteUri
        & $writeLog ("2/3 ブラウザで PDF 印刷を実行しています ({0})..." -f ([System.IO.Path]::GetFileName($BrowserPath)))

        $argList = @(
            '--headless',
            '--disable-gpu',
            '--no-pdf-header-footer',
            '--allow-file-access-from-files',
            '--run-all-compositor-stages-before-draw',
            ("--print-to-pdf=""$tmpRawPdf"""),
            ("""$htmlUri""")
        )
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = $BrowserPath
        $psi.Arguments = ($argList -join ' ')
        $psi.UseShellExecute = $false
        $psi.CreateNoWindow = $true
        $psi.RedirectStandardOutput = $true
        $psi.RedirectStandardError = $true

        $proc = [System.Diagnostics.Process]::Start($psi)
        try {
            $deadline = [DateTime]::UtcNow.AddSeconds(180)
            while (-not $proc.HasExited) {
                if ($null -ne $CancelState -and $CancelState['Cancelled']) {
                    try { $proc.Kill() } catch { }
                    throw 'ユーザーにより処理がキャンセルされました。'
                }
                if ([DateTime]::UtcNow -gt $deadline) {
                    try { $proc.Kill() } catch { }
                    throw 'ブラウザの PDF 印刷がタイムアウトしました（180秒）。'
                }
                if (-not $NoGui -and ('System.Windows.Forms.Application' -as [type])) {
                    [System.Windows.Forms.Application]::DoEvents()
                }
                Start-Sleep -Milliseconds 100
            }

            $stderrText = $proc.StandardError.ReadToEnd()
            if (-not (Test-Path -LiteralPath $tmpRawPdf) -or ((Get-Item -LiteralPath $tmpRawPdf).Length -eq 0)) {
                throw ("ブラウザの PDF 生成に失敗しました (ExitCode={0}): {1}" -f $proc.ExitCode, $stderrText)
            }
        } finally {
            $proc.Dispose()
        }

        if ($null -ne $CancelState -and $CancelState['Cancelled']) {
            throw 'ユーザーにより処理がキャンセルされました。'
        }

        & $writeLog "3/3 純 C# エンジンでしおり構築・マーカー除去・N-up 集約を行っています..."
        $ppRes = [MdToPdfTool.PurePdfPostProcessor]::Process($tmpRawPdf, $outFull, $htmlRes.Bookmarks, $opt)

        $gridText = "{0}x{1}" -f $ppRes.GridW, $ppRes.GridH
        & $writeLog ("完了: {0}" -f $outFull)
        & $writeLog ("  元ページ数: {0} → 出力ページ数: {1} (グリッド {2}, 空白補完 {3}p)" -f $ppRes.InputPageCount, $ppRes.OutputPageCount, $gridText, $ppRes.BlankPagesInserted)
        & $writeLog ("  しおり設定: {0} 件 (マーカー注釈除去: {1} 件)" -f $ppRes.BookmarksFound, $ppRes.DummyAnnotsRemoved)

        return [PSCustomObject]@{
            OutputPdf          = $outFull
            InputPages         = $ppRes.InputPageCount
            OutputPages        = $ppRes.OutputPageCount
            BookmarksFound     = $ppRes.BookmarksFound
            DummyAnnotsRemoved = $ppRes.DummyAnnotsRemoved
            BlankPagesInserted = $ppRes.BlankPagesInserted
            Grid               = $gridText
            OutWidthPt         = $ppRes.OutWidthPt
            OutHeightPt        = $ppRes.OutHeightPt
            Logs               = @($htmlRes.Logs)
        }
    } finally {
        try {
            if (Test-Path -LiteralPath $tmpDir) {
                Remove-Item -LiteralPath $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
            }
        } catch {
            # ignore cleanup error
        }
    }
}

# リンク付きヘルプ画面の共通部品
function New-HelpLinkLabel {
    param(
        [string]$Text,
        [string]$Url,
        [int]$X,
        [int]$Y,
        [int]$Width
    )
    $lnk = New-Object System.Windows.Forms.LinkLabel
    $lnk.Text = $Text
    $lnk.Tag = $Url
    $lnk.Location = New-Object System.Drawing.Point($X, $Y)
    $lnk.Size = New-Object System.Drawing.Size($Width, 20)
    $lnk.AutoEllipsis = $true
    $lnk.LinkArea = New-Object System.Windows.Forms.LinkArea(0, $Text.Length)
    $lnk.Add_LinkClicked({
        param($sender, $e)
        $url = [string]$sender.Tag
        if ([string]::IsNullOrWhiteSpace($url)) { return }
        try {
            Start-Process $url
        } catch {
            [System.Windows.Forms.MessageBox]::Show(('リンクを開けませんでした。' + [Environment]::NewLine + $url + [Environment]::NewLine + $_.Exception.Message), 'リンク') | Out-Null
        }
    })
    return $lnk
}

function New-HelpTextLabel {
    param(
        [string]$Text,
        [int]$X,
        [int]$Y,
        [int]$Width,
        [int]$Height
    )
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $Text
    $l.Location = New-Object System.Drawing.Point($X, $Y)
    $l.Size = New-Object System.Drawing.Size($Width, $Height)
    return $l
}

# Mermaid 図ツール (mmdc) のヘルプ画面を組み立てて返す（表示はしない。自動検証用）
function New-MmdcHelpDialog {
    [CmdletBinding()]
    param()
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = 'Mermaid 図ツール (mmdc) について'
    $dlg.Font = New-Object System.Drawing.Font('Yu Gothic UI', 9)
    $dlg.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::None
    $dlg.FormBorderStyle = 'FixedDialog'
    $dlg.MaximizeBox = $false
    $dlg.MinimizeBox = $false
    $dlg.ShowInTaskbar = $false
    $dlg.StartPosition = 'CenterParent'

    $intro = New-HelpTextLabel -Text ('mmdc は、Markdown の中に ```mermaid で書かれた図を画像に変換するための任意ツールです。' + [Environment]::NewLine + '正式な名前は @mermaid-js/mermaid-cli で、インストールすると mmdc.cmd というコマンドが入ります。') -X 16 -Y 14 -Width 608 -Height 40
    $dlg.Controls.Add($intro)

    $noNeed = New-HelpTextLabel -Text 'Mermaid 図（```mermaid）を使わない場合は空欄のままで問題ありません。' -X 16 -Y 60 -Width 608 -Height 22
    $noNeed.Font = New-Object System.Drawing.Font('Yu Gothic UI', 9, [System.Drawing.FontStyle]::Bold)
    $dlg.Controls.Add($noNeed)

    $howTo = New-HelpTextLabel -Text '図を画像にしたい場合の入れ方（リンクをクリックするとブラウザーで開きます）' -X 16 -Y 92 -Width 608 -Height 20
    $dlg.Controls.Add($howTo)

    $cap1 = New-HelpTextLabel -Text '1. Node.js をインストールします。' -X 16 -Y 118 -Width 608 -Height 20
    $dlg.Controls.Add($cap1)
    $lnkNode = New-HelpLinkLabel -Text 'Node.js 公式ダウンロード' -Url 'https://nodejs.org/' -X 32 -Y 139 -Width 160
    $dlg.Controls.Add($lnkNode)
    $urlNode = New-HelpTextLabel -Text 'https://nodejs.org/' -X 200 -Y 139 -Width 420 -Height 20
    $urlNode.ForeColor = [System.Drawing.Color]::DimGray
    $dlg.Controls.Add($urlNode)

    $cap2 = New-HelpTextLabel -Text '2. コマンドプロンプトで次を実行します。' -X 16 -Y 166 -Width 608 -Height 20
    $dlg.Controls.Add($cap2)
    $txtCmd = New-Object System.Windows.Forms.TextBox
    $txtCmd.Text = 'npm install -g @mermaid-js/mermaid-cli'
    $txtCmd.ReadOnly = $true
    $txtCmd.Location = New-Object System.Drawing.Point(32, 188)
    $txtCmd.Size = New-Object System.Drawing.Size(400, 24)
    $dlg.Controls.Add($txtCmd)
    $lnkCli = New-HelpLinkLabel -Text '@mermaid-js/mermaid-cli 公式（GitHub）' -Url 'https://github.com/mermaid-js/mermaid-cli' -X 32 -Y 218 -Width 280
    $dlg.Controls.Add($lnkCli)
    $urlCli = New-HelpTextLabel -Text 'https://github.com/mermaid-js/mermaid-cli' -X 320 -Y 218 -Width 304 -Height 20
    $urlCli.ForeColor = [System.Drawing.Color]::DimGray
    $dlg.Controls.Add($urlCli)

    $cap3 = New-HelpTextLabel -Text ('3. 導入後は %APPDATA%\npm\mmdc.cmd が自動検出されます。' + [Environment]::NewLine + '    自動検出されないときだけ、「参照...」で mmdc.cmd を選んでください。') -X 16 -Y 246 -Width 608 -Height 40
    $dlg.Controls.Add($cap3)

    $btnCopy = New-Object System.Windows.Forms.Button
    $btnCopy.Text = 'URLをコピー'
    $btnCopy.Location = New-Object System.Drawing.Point(392, 298)
    $btnCopy.Size = New-Object System.Drawing.Size(112, 30)
    $btnCopy.Tag = (@(
        'Node.js 公式ダウンロード: https://nodejs.org/',
        '@mermaid-js/mermaid-cli 公式（GitHub）: https://github.com/mermaid-js/mermaid-cli',
        'インストール: npm install -g @mermaid-js/mermaid-cli'
    ) -join [Environment]::NewLine)
    $btnCopy.Add_Click({
        param($sender, $e)
        try {
            [System.Windows.Forms.Clipboard]::SetText([string]$sender.Tag)
        } catch {
            [System.Windows.Forms.MessageBox]::Show(('コピーできませんでした。' + [Environment]::NewLine + $_.Exception.Message), 'URLをコピー') | Out-Null
        }
    })
    $dlg.Controls.Add($btnCopy)

    $btnClose = New-Object System.Windows.Forms.Button
    $btnClose.Text = '閉じる'
    $btnClose.Location = New-Object System.Drawing.Point(512, 298)
    $btnClose.Size = New-Object System.Drawing.Size(112, 30)
    $btnClose.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $dlg.Controls.Add($btnClose)
    $dlg.AcceptButton = $btnClose
    $dlg.CancelButton = $btnClose

    $dlg.ClientSize = New-Object System.Drawing.Size(640, 342)
    return $dlg
}

function Show-MmdcHelpDialog {
    [CmdletBinding()]
    param()
    $dlg = $null
    try {
        $dlg = New-MmdcHelpDialog
        [void]$dlg.ShowDialog()
    } catch {
        [System.Windows.Forms.MessageBox]::Show(('ヘルプ画面を表示できませんでした。' + [Environment]::NewLine + $_.Exception.Message), 'ヘルプ') | Out-Null
    } finally {
        if ($null -ne $dlg) { $dlg.Dispose() }
    }
}

# ==============================================================================
# WinForms GUI
# ==============================================================================
function Show-MdToPdfGui {
    [CmdletBinding()]
    param(
        # 画面を表示せず、組み立て済みの Form を返す（レイアウト自動検証用）
        [switch]$ReturnFormOnly
    )

    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $settings = Load-GuiSettings
    $cancelState = @{ Cancelled = $false }
    $isBusy = @{ Running = $false }

    $form = New-Object System.Windows.Forms.Form
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Font
    $form.Text = $script:AppTitle
    $form.StartPosition = 'CenterScreen'
    $form.Font = New-Object System.Drawing.Font('Yu Gothic UI', 9.5)
    # 現在のフォント寸法を基準にして、指定サイズ (840x740) がフォント差で拡大されないようにする
    $form.AutoScaleDimensions = $form.CurrentAutoScaleDimensions
    $form.Size = New-Object System.Drawing.Size(840, 740)
    $form.MinimumSize = New-Object System.Drawing.Size(780, 680)

    $toolTip = New-Object System.Windows.Forms.ToolTip
    $toolTip.AutoPopDelay = 20000
    $toolTip.InitialDelay = 400
    $toolTip.ReshowDelay = 200
    $toolTip.ShowAlways = $true

    $tabs = New-Object System.Windows.Forms.TabControl
    $tabs.Dock = 'Fill'
    $form.Controls.Add($tabs)

    # --------------------------------------------------------------------------
    # Layout helpers (TableLayoutPanel based: 参照... buttons never drift off-screen)
    # --------------------------------------------------------------------------
    $paleBlue = [System.Drawing.Color]::FromArgb(238, 246, 255)

    $newRootLayout = {
        param([int]$rowCount)
        $t = New-Object System.Windows.Forms.TableLayoutPanel
        $t.Dock = 'Fill'
        $t.ColumnCount = 1
        $t.RowCount = $rowCount
        $t.Padding = New-Object System.Windows.Forms.Padding(6, 6, 6, 6)
        [void]$t.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
        return $t
    }
    $addRowStyle = {
        param($table, [string]$kind, [single]$value)
        $st = if ($kind -eq 'Percent') { [System.Windows.Forms.SizeType]::Percent } else { [System.Windows.Forms.SizeType]::Absolute }
        [void]$table.RowStyles.Add((New-Object System.Windows.Forms.RowStyle($st, $value)))
    }
    $newGuidePanel = {
        param([string]$text)
        $p = New-Object System.Windows.Forms.Panel
        $p.Dock = 'Fill'
        $p.BackColor = $paleBlue
        $p.BorderStyle = 'FixedSingle'
        $p.Margin = New-Object System.Windows.Forms.Padding(3, 2, 3, 4)
        $l = New-Object System.Windows.Forms.Label
        $l.Dock = 'Fill'
        $l.Text = $text
        $l.TextAlign = 'MiddleLeft'
        $l.Padding = New-Object System.Windows.Forms.Padding(8, 2, 6, 2)
        $l.BackColor = $paleBlue
        $p.Controls.Add($l)
        return $p
    }
    $newPathRow = {
        # 4 columns: label (Absolute) | TextBox (Percent 100) | 参照... (Absolute 92) | ? (Absolute 34)
        $p = New-Object System.Windows.Forms.TableLayoutPanel
        $p.Dock = 'Fill'
        $p.ColumnCount = 4
        $p.RowCount = 1
        $p.Margin = New-Object System.Windows.Forms.Padding(0)
        [void]$p.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 206)))
        [void]$p.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
        [void]$p.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 92)))
        [void]$p.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 34)))
        [void]$p.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
        return $p
    }
    $newRowLabel = {
        param([string]$text)
        $l = New-Object System.Windows.Forms.Label
        $l.Text = $text
        $l.Dock = 'Fill'
        $l.TextAlign = 'MiddleLeft'
        $l.AutoEllipsis = $true
        $l.Margin = New-Object System.Windows.Forms.Padding(4, 0, 4, 0)
        return $l
    }
    $newBrowseButton = {
        $b = New-Object System.Windows.Forms.Button
        $b.Text = '参照...'
        $b.Dock = 'Fill'
        $b.Margin = New-Object System.Windows.Forms.Padding(4, 3, 3, 3)
        $b.UseVisualStyleBackColor = $true
        return $b
    }
    $newHintLabel = {
        param([string]$text)
        $l = New-Object System.Windows.Forms.Label
        $l.Text = $text
        $l.Dock = 'Fill'
        $l.TextAlign = 'MiddleLeft'
        $l.ForeColor = [System.Drawing.Color]::DimGray
        $l.Font = New-Object System.Drawing.Font('Yu Gothic UI', 8.5)
        $l.Margin = New-Object System.Windows.Forms.Padding(210, 0, 3, 0)
        return $l
    }
    $placeInRow = {
        param($row, $label, $textBox, $button, $helpButton)
        $textBox.Dock = 'Fill'
        $textBox.Margin = New-Object System.Windows.Forms.Padding(3, 5, 3, 3)
        $row.Controls.Add($label, 0, 0)
        $row.Controls.Add($textBox, 1, 0)
        $row.Controls.Add($button, 2, 0)
        if ($null -ne $helpButton) {
            $helpButton.Dock = 'Fill'
            $helpButton.Margin = New-Object System.Windows.Forms.Padding(1, 3, 3, 3)
            $row.Controls.Add($helpButton, 3, 0)
        }
    }

    # --------------------------------------------------------------------------
    # Tab 1: Markdown -> PDF
    # --------------------------------------------------------------------------
    $tabPdf = New-Object System.Windows.Forms.TabPage
    $tabPdf.Text = 'Markdown → しおり付き PDF 変換'
    $tabPdf.Size = New-Object System.Drawing.Size(810, 680)
    $tabPdf.UseVisualStyleBackColor = $true
    $tabs.TabPages.Add($tabPdf)

    $layPdf = & $newRootLayout 10
    & $addRowStyle $layPdf 'Absolute' 54   # 0 guide
    & $addRowStyle $layPdf 'Absolute' 34   # 1 input md
    & $addRowStyle $layPdf 'Absolute' 34   # 2 output pdf
    & $addRowStyle $layPdf 'Absolute' 34   # 3 browser
    & $addRowStyle $layPdf 'Absolute' 20   # 4 browser hint
    & $addRowStyle $layPdf 'Absolute' 34   # 5 mmdc
    & $addRowStyle $layPdf 'Absolute' 20   # 6 mmdc hint
    & $addRowStyle $layPdf 'Absolute' 212  # 7 options
    & $addRowStyle $layPdf 'Absolute' 44   # 8 actions
    & $addRowStyle $layPdf 'Percent' 100   # 9 log
    $tabPdf.Controls.Add($layPdf)

    $pnlGuidePdf = & $newGuidePanel 'Markdown (.md) を Windows 標準の Edge で PDF 化し、見出しから自動でしおりを付けます。
まず『入力 Markdown』を「参照...」またはドラッグ＆ドロップで選んでください（Edge・Mermaid は通常そのままで OK です）。'
    $layPdf.Controls.Add($pnlGuidePdf, 0, 0)

    $rowInMd = & $newPathRow
    $lblInMd = & $newRowLabel '入力 Markdown (.md):'
    $txtInMd = New-Object System.Windows.Forms.TextBox
    $txtInMd.AllowDrop = $true
    $txtInMd.Text = [string]$settings['InputMd']
    $btnInMd = & $newBrowseButton
    & $placeInRow $rowInMd $lblInMd $txtInMd $btnInMd $null
    $layPdf.Controls.Add($rowInMd, 0, 1)

    $rowOutPdf = & $newPathRow
    $lblOutPdf = & $newRowLabel '出力 PDF (.pdf):'
    $txtOutPdf = New-Object System.Windows.Forms.TextBox
    $txtOutPdf.Text = [string]$settings['OutputPdf']
    $btnOutPdf = & $newBrowseButton
    & $placeInRow $rowOutPdf $lblOutPdf $txtOutPdf $btnOutPdf $null
    $layPdf.Controls.Add($rowOutPdf, 0, 2)

    $rowBrowser = & $newPathRow
    $lblBrowser = & $newRowLabel 'Edge / Chrome パス:'
    $txtBrowser = New-Object System.Windows.Forms.TextBox
    $txtBrowser.Text = [string]$settings['BrowserPath']
    $btnBrowser = & $newBrowseButton
    & $placeInRow $rowBrowser $lblBrowser $txtBrowser $btnBrowser $null
    $layPdf.Controls.Add($rowBrowser, 0, 3)

    $lblBrowserHint = & $newHintLabel '※ 通常は自動検出された Edge のままで使えます（変更不要）'
    $layPdf.Controls.Add($lblBrowserHint, 0, 4)

    $rowMmdc = & $newPathRow
    $lblMmdc = & $newRowLabel 'Mermaid 図ツール (任意):'
    $txtMmdc = New-Object System.Windows.Forms.TextBox
    $txtMmdc.Text = [string]$settings['MmdcPath']
    $btnMmdc = & $newBrowseButton
    $btnMmdcHelp = New-Object System.Windows.Forms.Button
    $btnMmdcHelp.Text = '?'
    $btnMmdcHelp.Font = New-Object System.Drawing.Font('Yu Gothic UI', 9, [System.Drawing.FontStyle]::Bold)
    $btnMmdcHelp.UseVisualStyleBackColor = $true
    & $placeInRow $rowMmdc $lblMmdc $txtMmdc $btnMmdc $btnMmdcHelp
    $layPdf.Controls.Add($rowMmdc, 0, 5)

    $lblMmdcHint = & $newHintLabel '※ ```mermaid 図を画像化したい場合だけ mmdc.cmd を指定（不要なら空欄で OK）'
    $layPdf.Controls.Add($lblMmdcHint, 0, 6)

    # Options GroupBox
    $grpOpt = New-Object System.Windows.Forms.GroupBox
    $grpOpt.Text = '変換・N-up 集約・しおりオプション'
    $grpOpt.Dock = 'Fill'
    $grpOpt.Margin = New-Object System.Windows.Forms.Padding(3, 4, 3, 4)
    $layPdf.Controls.Add($grpOpt, 0, 7)

    $paperList = @('A0', 'A1', 'A2', 'A3', 'A4', 'A5', 'B4', 'B5', 'Letter', 'Legal')

    $lblPaper = New-Object System.Windows.Forms.Label
    $lblPaper.Text = '用紙サイズ:'
    $lblPaper.Location = New-Object System.Drawing.Point(14, 28)
    $lblPaper.Size = New-Object System.Drawing.Size(100, 22)
    $grpOpt.Controls.Add($lblPaper)

    $cmbPaper = New-Object System.Windows.Forms.ComboBox
    $cmbPaper.DropDownStyle = 'DropDownList'
    $cmbPaper.Location = New-Object System.Drawing.Point(120, 24)
    $cmbPaper.Size = New-Object System.Drawing.Size(110, 24)
    $cmbPaper.Items.AddRange($paperList)
    $cmbPaper.SelectedItem = if ($paperList -contains $settings['PaperSize']) { $settings['PaperSize'] } else { 'A4' }
    $grpOpt.Controls.Add($cmbPaper)

    $lblBreak = New-Object System.Windows.Forms.Label
    $lblBreak.Text = '改ページ見出し:'
    $lblBreak.Location = New-Object System.Drawing.Point(258, 28)
    $lblBreak.Size = New-Object System.Drawing.Size(110, 22)
    $grpOpt.Controls.Add($lblBreak)

    $cmbBreak = New-Object System.Windows.Forms.ComboBox
    $cmbBreak.DropDownStyle = 'DropDownList'
    $cmbBreak.Location = New-Object System.Drawing.Point(374, 24)
    $cmbBreak.Size = New-Object System.Drawing.Size(260, 24)
    $cmbBreak.Items.AddRange(@('h1 (H1のみ改ページ)', 'h2 (H1とH2両方で改ページ)'))
    $cmbBreak.SelectedIndex = if ([string]$settings['BreakHeading'] -eq 'h2') { 1 } else { 0 }
    $grpOpt.Controls.Add($cmbBreak)

    $chkImgBefore = New-Object System.Windows.Forms.CheckBox
    $chkImgBefore.Text = '画像・図の前で改ページ'
    $chkImgBefore.Location = New-Object System.Drawing.Point(16, 60)
    $chkImgBefore.Size = New-Object System.Drawing.Size(210, 24)
    $chkImgBefore.Checked = [bool]$settings['ImageBreakBefore']
    $grpOpt.Controls.Add($chkImgBefore)

    $chkImgAfter = New-Object System.Windows.Forms.CheckBox
    $chkImgAfter.Text = '画像・図の後で改ページ'
    $chkImgAfter.Location = New-Object System.Drawing.Point(258, 60)
    $chkImgAfter.Size = New-Object System.Drawing.Size(210, 24)
    $chkImgAfter.Checked = [bool]$settings['ImageBreakAfter']
    $grpOpt.Controls.Add($chkImgAfter)

    $lblCols = New-Object System.Windows.Forms.Label
    $lblCols.Text = 'N-up 集約ページ数:'
    $lblCols.Location = New-Object System.Drawing.Point(14, 96)
    $lblCols.Size = New-Object System.Drawing.Size(120, 22)
    $grpOpt.Controls.Add($lblCols)

    $colItems = @('1', '2', '4', '8', '16', '32', '64', '128')
    $cmbCols = New-Object System.Windows.Forms.ComboBox
    $cmbCols.DropDownStyle = 'DropDownList'
    $cmbCols.Location = New-Object System.Drawing.Point(138, 92)
    $cmbCols.Size = New-Object System.Drawing.Size(92, 24)
    $cmbCols.Items.AddRange($colItems)
    $colStr = [string]$settings['Columns']
    $cmbCols.SelectedItem = if ($colItems -contains $colStr) { $colStr } else { '1' }
    $grpOpt.Controls.Add($cmbCols)

    $lblTilePaper = New-Object System.Windows.Forms.Label
    $lblTilePaper.Text = '集約出力用紙サイズ:'
    $lblTilePaper.Location = New-Object System.Drawing.Point(258, 96)
    $lblTilePaper.Size = New-Object System.Drawing.Size(130, 22)
    $grpOpt.Controls.Add($lblTilePaper)

    $tilePaperList = @('入力用紙と同じ') + $paperList
    $cmbTilePaper = New-Object System.Windows.Forms.ComboBox
    $cmbTilePaper.DropDownStyle = 'DropDownList'
    $cmbTilePaper.Location = New-Object System.Drawing.Point(392, 92)
    $cmbTilePaper.Size = New-Object System.Drawing.Size(140, 24)
    $cmbTilePaper.Items.AddRange($tilePaperList)
    $tpVal = [string]$settings['TilePaperSize']
    $cmbTilePaper.SelectedItem = if ($paperList -contains $tpVal) { $tpVal } else { '入力用紙と同じ' }
    $grpOpt.Controls.Add($cmbTilePaper)

    $chkSecBreak = New-Object System.Windows.Forms.CheckBox
    $chkSecBreak.Text = 'セクション改ページ（各H1を出力ページ左上から開始）'
    $chkSecBreak.Location = New-Object System.Drawing.Point(16, 128)
    $chkSecBreak.Size = New-Object System.Drawing.Size(370, 24)
    $chkSecBreak.Checked = [bool]$settings['SectionBreak']
    $grpOpt.Controls.Add($chkSecBreak)

    $lblBmX = New-Object System.Windows.Forms.Label
    $lblBmX.Text = 'しおり X座標 (mm・空欄=既定):'
    $lblBmX.Location = New-Object System.Drawing.Point(396, 130)
    $lblBmX.Size = New-Object System.Drawing.Size(192, 22)
    $grpOpt.Controls.Add($lblBmX)

    $txtBmX = New-Object System.Windows.Forms.TextBox
    $txtBmX.Location = New-Object System.Drawing.Point(592, 127)
    $txtBmX.Size = New-Object System.Drawing.Size(96, 24)
    $txtBmX.Text = [string]$settings['BookmarkXMm']
    $grpOpt.Controls.Add($txtBmX)

    $chkFolderBm = New-Object System.Windows.Forms.CheckBox
    $chkFolderBm.Text = '大見出しの \ 区切りをフォルダ階層しおりにする'
    $chkFolderBm.Location = New-Object System.Drawing.Point(16, 162)
    $chkFolderBm.Size = New-Object System.Drawing.Size(420, 24)
    $chkFolderBm.Checked = [bool]$settings['FolderHierarchyBookmarks']
    $grpOpt.Controls.Add($chkFolderBm)

    # Action buttons row
    $pnlActions = New-Object System.Windows.Forms.FlowLayoutPanel
    $pnlActions.Dock = 'Fill'
    $pnlActions.FlowDirection = 'LeftToRight'
    $pnlActions.WrapContents = $false
    $pnlActions.Margin = New-Object System.Windows.Forms.Padding(0)
    $layPdf.Controls.Add($pnlActions, 0, 8)

    $btnRunPdf = New-Object System.Windows.Forms.Button
    $btnRunPdf.Text = 'PDF変換を実行'
    $btnRunPdf.Size = New-Object System.Drawing.Size(160, 34)
    $btnRunPdf.Margin = New-Object System.Windows.Forms.Padding(3, 4, 8, 4)
    $btnRunPdf.Font = New-Object System.Drawing.Font('Yu Gothic UI', 10, [System.Drawing.FontStyle]::Bold)
    $pnlActions.Controls.Add($btnRunPdf)

    $btnCancelPdf = New-Object System.Windows.Forms.Button
    $btnCancelPdf.Text = 'キャンセル'
    $btnCancelPdf.Size = New-Object System.Drawing.Size(105, 34)
    $btnCancelPdf.Margin = New-Object System.Windows.Forms.Padding(3, 4, 8, 4)
    $btnCancelPdf.Enabled = $false
    $pnlActions.Controls.Add($btnCancelPdf)

    $btnOpenOutDir = New-Object System.Windows.Forms.Button
    $btnOpenOutDir.Text = '出力フォルダを開く'
    $btnOpenOutDir.Size = New-Object System.Drawing.Size(145, 34)
    $btnOpenOutDir.Margin = New-Object System.Windows.Forms.Padding(3, 4, 8, 4)
    $pnlActions.Controls.Add($btnOpenOutDir)

    # Log box
    $txtLog = New-Object System.Windows.Forms.TextBox
    $txtLog.Dock = 'Fill'
    $txtLog.Margin = New-Object System.Windows.Forms.Padding(3, 4, 3, 3)
    $txtLog.Multiline = $true
    $txtLog.ScrollBars = 'Vertical'
    $txtLog.ReadOnly = $true
    $txtLog.Font = New-Object System.Drawing.Font('Consolas', 9)
    $layPdf.Controls.Add($txtLog, 0, 9)

    # --------------------------------------------------------------------------
    # Tab 2: Image Folder -> Markdown (generate_image_markdown)
    # --------------------------------------------------------------------------
    $tabImg = New-Object System.Windows.Forms.TabPage
    $tabImg.Text = '画像フォルダ → Markdown 生成'
    $tabImg.Size = New-Object System.Drawing.Size(810, 680)
    $tabImg.UseVisualStyleBackColor = $true
    $tabs.TabPages.Add($tabImg)

    $layImg = & $newRootLayout 7
    & $addRowStyle $layImg 'Absolute' 54   # 0 guide
    & $addRowStyle $layImg 'Absolute' 34   # 1 image dir
    & $addRowStyle $layImg 'Absolute' 34   # 2 output md
    & $addRowStyle $layImg 'Absolute' 24   # 3 note
    & $addRowStyle $layImg 'Absolute' 30   # 4 checkbox
    & $addRowStyle $layImg 'Absolute' 44   # 5 buttons
    & $addRowStyle $layImg 'Percent' 100   # 6 preview
    $tabImg.Controls.Add($layImg)

    $pnlGuideImg = & $newGuidePanel '選択したフォルダ内の画像（サブフォルダ含む）をフォルダ見出し付きの Markdown にまとめます。
そのままタブ 1 へ送ってしおり付き PDF にできます。'
    $layImg.Controls.Add($pnlGuideImg, 0, 0)

    $rowImgDir = & $newPathRow
    $lblImgDir = & $newRowLabel '入力画像フォルダ:'
    $txtImgDir = New-Object System.Windows.Forms.TextBox
    $txtImgDir.AllowDrop = $true
    $txtImgDir.Text = [string]$settings['ImageInputDir']
    $btnImgDir = & $newBrowseButton
    & $placeInRow $rowImgDir $lblImgDir $txtImgDir $btnImgDir $null
    $layImg.Controls.Add($rowImgDir, 0, 1)

    $rowImgMd = & $newPathRow
    $lblImgMd = & $newRowLabel '出力 Markdown (.md):'
    $txtImgMd = New-Object System.Windows.Forms.TextBox
    $txtImgMd.Text = [string]$settings['ImageOutputMd']
    $btnImgMd = & $newBrowseButton
    & $placeInRow $rowImgMd $lblImgMd $txtImgMd $btnImgMd $null
    $layImg.Controls.Add($rowImgMd, 0, 2)

    $lblImgNote = & $newHintLabel '対象拡張子: .png, .jpg, .jpeg, .gif, .webp, .bmp, .tif, .tiff, .svg（サブフォルダごとに # 見出しで自動分類）'
    $lblImgNote.Margin = New-Object System.Windows.Forms.Padding(8, 0, 3, 0)
    $layImg.Controls.Add($lblImgNote, 0, 3)

    $chkAutoPdf = New-Object System.Windows.Forms.CheckBox
    $chkAutoPdf.Text = '生成後そのまま PDF 変換も実行する'
    $chkAutoPdf.Dock = 'Fill'
    $chkAutoPdf.Margin = New-Object System.Windows.Forms.Padding(8, 2, 3, 2)
    $chkAutoPdf.Checked = [bool]$settings['AutoPdfAfterImg']
    $layImg.Controls.Add($chkAutoPdf, 0, 4)

    $pnlImgActions = New-Object System.Windows.Forms.FlowLayoutPanel
    $pnlImgActions.Dock = 'Fill'
    $pnlImgActions.FlowDirection = 'LeftToRight'
    $pnlImgActions.WrapContents = $false
    $pnlImgActions.Margin = New-Object System.Windows.Forms.Padding(0)
    $layImg.Controls.Add($pnlImgActions, 0, 5)

    $btnGenMdOnly = New-Object System.Windows.Forms.Button
    $btnGenMdOnly.Text = 'Markdown を生成'
    $btnGenMdOnly.Size = New-Object System.Drawing.Size(165, 34)
    $btnGenMdOnly.Margin = New-Object System.Windows.Forms.Padding(3, 4, 10, 4)
    $btnGenMdOnly.Font = New-Object System.Drawing.Font('Yu Gothic UI', 9.5, [System.Drawing.FontStyle]::Bold)
    $pnlImgActions.Controls.Add($btnGenMdOnly)

    $btnGenAndSend = New-Object System.Windows.Forms.Button
    $btnGenAndSend.Text = 'Markdown を生成して PDF 変換タブへ送る'
    $btnGenAndSend.Size = New-Object System.Drawing.Size(290, 34)
    $btnGenAndSend.Margin = New-Object System.Windows.Forms.Padding(3, 4, 8, 4)
    $pnlImgActions.Controls.Add($btnGenAndSend)

    $txtImgPreview = New-Object System.Windows.Forms.TextBox
    $txtImgPreview.Dock = 'Fill'
    $txtImgPreview.Margin = New-Object System.Windows.Forms.Padding(3, 4, 3, 3)
    $txtImgPreview.Multiline = $true
    $txtImgPreview.ScrollBars = 'Both'
    $txtImgPreview.ReadOnly = $true
    $txtImgPreview.Font = New-Object System.Drawing.Font('Consolas', 9)
    $layImg.Controls.Add($txtImgPreview, 0, 6)

    # --------------------------------------------------------------------------
    # Tab 3: Merge Multiple Markdown Files (Folder Hierarchy Bookmarks)
    # --------------------------------------------------------------------------
    $tabMerge = New-Object System.Windows.Forms.TabPage
    $tabMerge.Text = '複数MD結合（フォルダ階層しおり）'
    $tabMerge.Size = New-Object System.Drawing.Size(810, 680)
    $tabMerge.UseVisualStyleBackColor = $true
    $tabs.TabPages.Add($tabMerge)

    $layMerge = & $newRootLayout 8
    & $addRowStyle $layMerge 'Absolute' 54   # 0 guide
    & $addRowStyle $layMerge 'Absolute' 34   # 1 input dir
    & $addRowStyle $layMerge 'Absolute' 34   # 2 output md
    & $addRowStyle $layMerge 'Absolute' 24   # 3 note
    & $addRowStyle $layMerge 'Absolute' 30   # 4 checkboxes
    & $addRowStyle $layMerge 'Absolute' 30   # 5 auto pdf
    & $addRowStyle $layMerge 'Absolute' 44   # 6 buttons
    & $addRowStyle $layMerge 'Percent' 100   # 7 preview
    $tabMerge.Controls.Add($layMerge)

    $pnlGuideMerge = & $newGuidePanel '選択したフォルダ配下の複数 .md を結合します。ファイル名（サブフォルダは \ 区切り）を大見出しにし、
PDF 化時にフォルダ構成そのままの多階層しおりを作ります。'
    $layMerge.Controls.Add($pnlGuideMerge, 0, 0)

    $rowMergeDir = & $newPathRow
    $lblMergeDir = & $newRowLabel '入力フォルダ（複数MD）:'
    $txtMergeDir = New-Object System.Windows.Forms.TextBox
    $txtMergeDir.AllowDrop = $true
    $txtMergeDir.Text = [string]$settings['MergeInputDir']
    $btnMergeDir = & $newBrowseButton
    & $placeInRow $rowMergeDir $lblMergeDir $txtMergeDir $btnMergeDir $null
    $layMerge.Controls.Add($rowMergeDir, 0, 1)

    $rowMergeOut = & $newPathRow
    $lblMergeOutMd = & $newRowLabel '結合後 Markdown (.md):'
    $txtMergeOutMd = New-Object System.Windows.Forms.TextBox
    $txtMergeOutMd.Text = [string]$settings['MergeOutputMd']
    $btnMergeOutMd = & $newBrowseButton
    & $placeInRow $rowMergeOut $lblMergeOutMd $txtMergeOutMd $btnMergeOutMd $null
    $layMerge.Controls.Add($rowMergeOut, 0, 2)

    $lblMergeNote = & $newHintLabel 'フォルダ配下の .md を再帰結合（大見出し: ファイル名 / サブフォルダ配下は サブフォルダ\ファイル名 → しおりにフォルダ階層を維持）'
    $lblMergeNote.Margin = New-Object System.Windows.Forms.Padding(8, 0, 3, 0)
    $layMerge.Controls.Add($lblMergeNote, 0, 3)

    $pnlMergeChk = New-Object System.Windows.Forms.FlowLayoutPanel
    $pnlMergeChk.Dock = 'Fill'
    $pnlMergeChk.FlowDirection = 'LeftToRight'
    $pnlMergeChk.WrapContents = $false
    $pnlMergeChk.Margin = New-Object System.Windows.Forms.Padding(0)
    $layMerge.Controls.Add($pnlMergeChk, 0, 4)

    $chkMergeShift = New-Object System.Windows.Forms.CheckBox
    $chkMergeShift.Text = '元ファイル内の見出しを1段下げる（# → ##）'
    $chkMergeShift.AutoSize = $true
    $chkMergeShift.Margin = New-Object System.Windows.Forms.Padding(8, 4, 24, 2)
    $chkMergeShift.Checked = [bool]$settings['MergeShiftHeadings']
    $pnlMergeChk.Controls.Add($chkMergeShift)

    $chkMergeRebase = New-Object System.Windows.Forms.CheckBox
    $chkMergeRebase.Text = '相対画像パスを結合先基準に自動補正'
    $chkMergeRebase.AutoSize = $true
    $chkMergeRebase.Margin = New-Object System.Windows.Forms.Padding(4, 4, 8, 2)
    $chkMergeRebase.Checked = [bool]$settings['MergeRebaseImages']
    $pnlMergeChk.Controls.Add($chkMergeRebase)

    $chkMergeAutoPdf = New-Object System.Windows.Forms.CheckBox
    $chkMergeAutoPdf.Text = '結合後そのまま PDF 変換も実行（タブ1の設定を使用）'
    $chkMergeAutoPdf.Dock = 'Fill'
    $chkMergeAutoPdf.Margin = New-Object System.Windows.Forms.Padding(8, 2, 3, 2)
    $chkMergeAutoPdf.Checked = [bool]$settings['AutoPdfAfterMerge']
    $layMerge.Controls.Add($chkMergeAutoPdf, 0, 5)

    $pnlMergeActions = New-Object System.Windows.Forms.FlowLayoutPanel
    $pnlMergeActions.Dock = 'Fill'
    $pnlMergeActions.FlowDirection = 'LeftToRight'
    $pnlMergeActions.WrapContents = $false
    $pnlMergeActions.Margin = New-Object System.Windows.Forms.Padding(0)
    $layMerge.Controls.Add($pnlMergeActions, 0, 6)

    $btnMergeOnly = New-Object System.Windows.Forms.Button
    $btnMergeOnly.Text = '複数MDを結合'
    $btnMergeOnly.Size = New-Object System.Drawing.Size(165, 34)
    $btnMergeOnly.Margin = New-Object System.Windows.Forms.Padding(3, 4, 10, 4)
    $btnMergeOnly.Font = New-Object System.Drawing.Font('Yu Gothic UI', 9.5, [System.Drawing.FontStyle]::Bold)
    $pnlMergeActions.Controls.Add($btnMergeOnly)

    $btnMergeAndSend = New-Object System.Windows.Forms.Button
    $btnMergeAndSend.Text = '結合してPDF変換タブへ送る'
    $btnMergeAndSend.Size = New-Object System.Drawing.Size(260, 34)
    $btnMergeAndSend.Margin = New-Object System.Windows.Forms.Padding(3, 4, 8, 4)
    $pnlMergeActions.Controls.Add($btnMergeAndSend)

    $txtMergePreview = New-Object System.Windows.Forms.TextBox
    $txtMergePreview.Dock = 'Fill'
    $txtMergePreview.Margin = New-Object System.Windows.Forms.Padding(3, 4, 3, 3)
    $txtMergePreview.Multiline = $true
    $txtMergePreview.ScrollBars = 'Both'
    $txtMergePreview.ReadOnly = $true
    $txtMergePreview.Font = New-Object System.Drawing.Font('Consolas', 9)
    $layMerge.Controls.Add($txtMergePreview, 0, 7)

    # --------------------------------------------------------------------------
    # Tab 4: User Guide
    # --------------------------------------------------------------------------
    $tabHelp = New-Object System.Windows.Forms.TabPage
    $tabHelp.Text = '使い方・設定ガイド'
    $tabHelp.Size = New-Object System.Drawing.Size(810, 680)
    $tabHelp.UseVisualStyleBackColor = $true
    $tabHelp.Padding = New-Object System.Windows.Forms.Padding(8)
    $tabs.TabPages.Add($tabHelp)

    $guideLines = @(
        '■ 使い方・設定ガイド',
        '',
        '● 3つのタブの使い分け',
        '  ・タブ1「Markdown → しおり付き PDF 変換」',
        '      Markdown (.md) を PDF にし、見出しから自動でしおり（ブックマーク）を付けます。',
        '  ・タブ2「画像フォルダ → Markdown 生成」',
        '      フォルダ内の画像（サブフォルダ含む）を、フォルダごとの見出し付き Markdown にまとめます。',
        '  ・タブ3「複数MD結合（フォルダ階層しおり）」',
        '      フォルダ配下の複数の .md を 1 つに結合します。ファイル名（サブフォルダは \ 区切り）が大見出しになり、',
        '      PDF 化するとフォルダ構成そのままの多階層しおりになります。',
        '',
        '● 基本の使い方（3ステップ）',
        '  1. 使いたいタブを開き、入力欄の右にある「参照...」を押してファイルやフォルダを選びます。',
        '     （入力欄へファイルやフォルダをドラッグ＆ドロップしても選べます）',
        '  2. 出力先は自動で入ります。変えたいときだけ「参照...」で指定してください。',
        '  3. 「PDF変換を実行」「Markdown を生成」「複数MDを結合」などのボタンを押します。',
        '     タブ2・タブ3の「〜PDF 変換タブへ送る」を押すと、結果をタブ1の入力に入れて移動します。',
        '',
        '● 「Edge / Chrome パス」と「Mermaid 図ツール (mmdc)」',
        '  ・Edge / Chrome パス: PDF 化に使うブラウザです。通常は自動検出された Edge のままで使えます（変更不要）。',
        '  ・Mermaid 図ツール (mmdc): Markdown 内の ```mermaid で書かれた図を画像に変換するための任意ツール',
        '      （@mermaid-js/mermaid-cli）のコマンド mmdc.cmd の場所です。',
        '  ・Mermaid 図を使わない場合は空欄のままで問題なく動作します。',
        '      未指定でも変換は止まらず、Mermaid のコードがそのまま文字として表示されるだけです。',
        '  ・図を画像にしたい場合の入れ方:',
        '      1) Node.js (https://nodejs.org/) をインストールします。',
        '      2) コマンドプロンプトで  npm install -g @mermaid-js/mermaid-cli  を実行します。',
        '      3) %APPDATA%\npm\mmdc.cmd に入り、次回起動時に自動検出されます。',
        '         自動検出されないときだけ「参照...」で mmdc.cmd を選んでください。',
        '      右の「?」ボタンでも同じ説明を表示できます。',
        '',
        '● よく使うオプション（タブ1）',
        '  ・N-up 集約ページ数: 2・4・8 などを選ぶと、複数ページを 1 枚に並べてまとめます（1 = そのまま）。',
        '      「集約出力用紙サイズ」で、まとめた後の用紙を変えられます。',
        '  ・セクション改ページ: N-up のとき、各大見出し（H1）を出力ページの左上から始めます。',
        '  ・改ページ見出し / 画像・図の前後で改ページ: どこでページを区切るかを決めます。',
        '  ・フォルダ階層しおり: 大見出しに含まれる \ 区切りを、フォルダ → サブフォルダ → ファイル の',
        '      多階層しおりにします（既定でオン。タブ3で結合した Markdown 向け）。',
        '  ・しおり X座標 (mm): しおりのリンク位置の横座標です。空欄なら既定値を使います。',
        '',
        '● よくある質問',
        '  Q. PDF で画像が表示されません。',
        '  A. 画像ファイルが Markdown に書かれた場所（相対パス）にあるか確認してください。',
        '     タブ3では「相対画像パスを結合先基準に自動補正」をオンにしておくとずれにくくなります。',
        '  Q. 変換でエラーになります / PDF が更新されません。',
        '  A. 出力先の PDF を Adobe Acrobat や Edge などで開いたままにしていないか確認し、',
        '     閉じてからもう一度実行してください。',
        '  Q. ドラッグ＆ドロップは使えますか？',
        '  A. はい。タブ1の「入力 Markdown」、タブ2の「入力画像フォルダ」、タブ3の「入力フォルダ（複数MD）」に',
        '     ファイルやフォルダをドロップできます。',
        '  Q. Mermaid 図が文字のまま表示されます。',
        '  A. mmdc が指定されていないか見つからない状態です。上の「入れ方」を参考に mmdc.cmd を指定してください。',
        '  Q. 設定は保存されますか？',
        '  A. 画面を閉じると、入力欄やオプションの状態がスクリプトと同じフォルダの設定ファイルに保存され、',
        '     次回起動時に復元されます。'
    )
    $txtHelp = New-Object System.Windows.Forms.TextBox
    $txtHelp.Multiline = $true
    $txtHelp.ReadOnly = $true
    $txtHelp.ScrollBars = 'Vertical'
    $txtHelp.Dock = 'Fill'
    $txtHelp.WordWrap = $true
    $txtHelp.BackColor = [System.Drawing.Color]::White
    $txtHelp.Font = New-Object System.Drawing.Font('Yu Gothic UI', 9.5)
    $txtHelp.Text = ($guideLines -join "`r`n")
    $txtHelp.TabStop = $false
    $txtHelp.HideSelection = $true
    $txtHelp.Select(0, 0)
    # タブを開いたときに全文が選択状態（青反転）にならないようにする
    $txtHelp.Add_GotFocus({ $script:txtHelp.SelectionLength = 0 })
    $tabHelp.Add_Enter({ $script:txtHelp.SelectionLength = 0 })
    $tabHelp.Controls.Add($txtHelp)

    # --------------------------------------------------------------------------
    # ToolTips
    # --------------------------------------------------------------------------
    $toolTip.SetToolTip($txtInMd, 'PDF にしたい Markdown (.md) のパスです。「参照...」で選ぶか、ファイルをここへドラッグ＆ドロップしてください。')
    $toolTip.SetToolTip($btnInMd, 'ファイル選択ダイアログを開いて、入力 Markdown (.md) を選びます。')
    $toolTip.SetToolTip($txtOutPdf, '出力する PDF の保存先です。空欄なら入力 Markdown と同じ場所・同じ名前の .pdf になります。')
    $toolTip.SetToolTip($btnOutPdf, '保存ダイアログを開いて、出力 PDF の保存先を選びます。')
    $toolTip.SetToolTip($txtBrowser, 'PDF 化に使う Edge / Chrome の実行ファイル (msedge.exe など) です。通常は自動検出されたままで変更不要です。')
    $toolTip.SetToolTip($btnBrowser, 'Edge / Chrome の実行ファイルを選びます（通常は変更不要）。')
    $toolTip.SetToolTip($txtMmdc, '任意: Mermaid 図を画像に変換する mmdc.cmd のパスです。Mermaid 図を使わない場合は空欄で OK です。')
    $toolTip.SetToolTip($btnMmdc, 'mmdc.cmd（@mermaid-js/mermaid-cli）を選びます。不要なら空欄のままで構いません。')
    $toolTip.SetToolTip($btnMmdcHelp, 'Mermaid 図ツール (mmdc) とは何か、空欄でよい理由、入れ方を表示します。')
    $toolTip.SetToolTip($cmbPaper, 'PDF の用紙サイズを選びます（既定 A4）。')
    $toolTip.SetToolTip($cmbBreak, 'どの見出しでページを区切るかを選びます。')
    $toolTip.SetToolTip($chkImgBefore, 'オンにすると、画像・図の直前で改ページします。')
    $toolTip.SetToolTip($chkImgAfter, 'オンにすると、画像・図の直後で改ページします。')
    $toolTip.SetToolTip($cmbCols, '1 枚にまとめるページ数です。1 はそのまま、2・4・8 などで N-up 集約します。')
    $toolTip.SetToolTip($cmbTilePaper, 'N-up 集約した後の用紙サイズです。「入力用紙と同じ」なら変えません。')
    $toolTip.SetToolTip($chkSecBreak, 'N-up 集約のとき、各大見出し（H1）を出力ページの左上から始めます。')
    $toolTip.SetToolTip($txtBmX, 'しおりリンク位置の横座標 (mm) です。空欄なら既定値を使います。')
    $toolTip.SetToolTip($chkFolderBm, '大見出しの \ 区切りを、フォルダ → サブフォルダ → ファイル の多階層しおりにします。')
    $toolTip.SetToolTip($btnRunPdf, '入力 Markdown をしおり付き PDF に変換します。')
    $toolTip.SetToolTip($btnCancelPdf, '実行中の PDF 変換を中止します。')
    $toolTip.SetToolTip($btnOpenOutDir, '出力 PDF のあるフォルダをエクスプローラーで開きます。')
    $toolTip.SetToolTip($txtLog, '変換の進み具合やエラーを表示します。')

    $toolTip.SetToolTip($txtImgDir, '画像が入っているフォルダです。「参照...」で選ぶか、フォルダをここへドラッグ＆ドロップしてください。')
    $toolTip.SetToolTip($btnImgDir, 'フォルダ選択ダイアログを開いて、画像フォルダを選びます。')
    $toolTip.SetToolTip($txtImgMd, '生成する Markdown の保存先です。空欄なら画像フォルダ内の images.md になります。')
    $toolTip.SetToolTip($btnImgMd, '保存ダイアログを開いて、出力 Markdown の保存先を選びます。')
    $toolTip.SetToolTip($chkAutoPdf, 'オンにすると、Markdown 生成のあと続けてタブ1の設定で PDF 変換します。')
    $toolTip.SetToolTip($btnGenMdOnly, '画像フォルダから Markdown を生成します。')
    $toolTip.SetToolTip($btnGenAndSend, 'Markdown を生成し、タブ1の入力に入れて PDF 変換タブへ移動します。')
    $toolTip.SetToolTip($txtImgPreview, '生成した Markdown の内容を表示します。')

    $toolTip.SetToolTip($txtMergeDir, '結合したい .md が入っているフォルダです（サブフォルダ含む）。「参照...」かドラッグ＆ドロップで選べます。')
    $toolTip.SetToolTip($btnMergeDir, 'フォルダ選択ダイアログを開いて、結合する Markdown フォルダを選びます。')
    $toolTip.SetToolTip($txtMergeOutMd, '結合した Markdown の保存先です。空欄なら入力フォルダの隣に「フォルダ名_merged.md」を作ります。')
    $toolTip.SetToolTip($btnMergeOutMd, '保存ダイアログを開いて、結合後 Markdown の保存先を選びます。')
    $toolTip.SetToolTip($chkMergeShift, '各ファイル内の見出しを1段下げて、ファイル名の大見出しの下にぶら下げます。')
    $toolTip.SetToolTip($chkMergeRebase, '各ファイル内の相対画像パスを、結合後 Markdown の場所から見たパスに直します。')
    $toolTip.SetToolTip($chkMergeAutoPdf, 'オンにすると、結合のあと続けてタブ1の設定で PDF 変換します。')
    $toolTip.SetToolTip($btnMergeOnly, 'フォルダ配下の複数 .md を 1 つに結合します。')
    $toolTip.SetToolTip($btnMergeAndSend, '結合した Markdown をタブ1の入力に入れて PDF 変換タブへ移動します。')
    $toolTip.SetToolTip($txtMergePreview, '結合した Markdown の内容と結合順を表示します。')
    $toolTip.SetToolTip($txtHelp, 'このツールの使い方と設定の説明です。')

    $mmdcHelpText = @(
        'Mermaid 図ツール (mmdc) とは',
        '',
        'mmdc は、Markdown の中に ```mermaid で書かれた図を画像に変換するための任意ツールです。',
        '正式な名前は @mermaid-js/mermaid-cli で、インストールすると mmdc.cmd というコマンドが入ります。',
        '',
        '● Mermaid 図を使わない場合',
        '  この欄は空欄のままで問題なく動作します。',
        '  未指定でも変換は止まらず、Mermaid のコードがそのまま文字として表示されるだけです。',
        '',
        '● 図を画像にしたい場合の入れ方',
        '  1. Node.js (https://nodejs.org/) をインストールします。',
        '  2. コマンドプロンプトで次を実行します。',
        '       npm install -g @mermaid-js/mermaid-cli',
        '  3. %APPDATA%\npm\mmdc.cmd に入り、次回起動時に自動検出されます。',
        '     自動検出されないときだけ、「参照...」で mmdc.cmd を選んでください。'
    ) -join "`r`n"

    # --------------------------------------------------------------------------
    # Event Handlers
    # --------------------------------------------------------------------------
    $appendLog = {
        param([string]$msg)
        $ts = [DateTime]::Now.ToString('HH:mm:ss')
        $txtLog.AppendText(("[$ts] $msg`r`n"))
        [System.Windows.Forms.Application]::DoEvents()
    }

    $collectSettings = {
        return @{
            InputMd          = $txtInMd.Text.Trim()
            OutputPdf        = $txtOutPdf.Text.Trim()
            BrowserPath      = $txtBrowser.Text.Trim()
            MmdcPath         = $txtMmdc.Text.Trim()
            PaperSize        = [string]$cmbPaper.SelectedItem
            BreakHeading     = if ($cmbBreak.SelectedIndex -eq 1) { 'h2' } else { 'h1' }
            ImageBreakBefore = [bool]$chkImgBefore.Checked
            ImageBreakAfter  = [bool]$chkImgAfter.Checked
            Columns          = [int]$cmbCols.SelectedItem
            TilePaperSize    = if ([string]$cmbTilePaper.SelectedItem -eq '入力用紙と同じ') { '' } else { [string]$cmbTilePaper.SelectedItem }
            SectionBreak     = [bool]$chkSecBreak.Checked
            BookmarkXMm      = $txtBmX.Text.Trim()
            FolderHierarchyBookmarks = [bool]$chkFolderBm.Checked
            ImageInputDir            = $txtImgDir.Text.Trim()
            ImageOutputMd            = $txtImgMd.Text.Trim()
            AutoPdfAfterImg          = [bool]$chkAutoPdf.Checked
            MergeInputDir            = $txtMergeDir.Text.Trim()
            MergeOutputMd            = $txtMergeOutMd.Text.Trim()
            MergeShiftHeadings       = [bool]$chkMergeShift.Checked
            MergeRebaseImages        = [bool]$chkMergeRebase.Checked
            AutoPdfAfterMerge        = [bool]$chkMergeAutoPdf.Checked
        }
    }

    $autoFillPdfPath = {
        param([string]$mdPath)
        if (-not [string]::IsNullOrWhiteSpace($mdPath)) {
            $txtOutPdf.Text = [System.IO.Path]::ChangeExtension($mdPath, '.pdf')
        }
    }

    # Drag & Drop on Input MD textbox
    $txtInMd.Add_DragEnter({
        param($s, $e)
        if ($e.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
            $e.Effect = [System.Windows.Forms.DragDropEffects]::Copy
        }
    })
    $txtInMd.Add_DragDrop({
        param($s, $e)
        $files = $e.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
        if ($files -and $files.Length -gt 0) {
            $txtInMd.Text = $files[0]
            & $autoFillPdfPath $files[0]
        }
    })

    # Drag & Drop on Image Folder textbox
    $txtImgDir.Add_DragEnter({
        param($s, $e)
        if ($e.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
            $e.Effect = [System.Windows.Forms.DragDropEffects]::Copy
        }
    })
    $txtImgDir.Add_DragDrop({
        param($s, $e)
        $files = $e.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
        if ($files -and $files.Length -gt 0 -and (Test-Path -LiteralPath $files[0] -PathType Container)) {
            $txtImgDir.Text = $files[0]
            $txtImgMd.Text = Join-Path $files[0] 'images.md'
        }
    })

    $btnInMd.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Filter = 'Markdown ファイル (*.md;*.markdown)|*.md;*.markdown|すべてのファイル (*.*)|*.*'
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $txtInMd.Text = $dlg.FileName
            & $autoFillPdfPath $dlg.FileName
        }
    })

    $btnOutPdf.Add_Click({
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Filter = 'PDF ファイル (*.pdf)|*.pdf'
        if (-not [string]::IsNullOrWhiteSpace($txtOutPdf.Text)) {
            $dlg.FileName = [System.IO.Path]::GetFileName($txtOutPdf.Text)
            $dir = [System.IO.Path]::GetDirectoryName($txtOutPdf.Text)
            if ($dir -and (Test-Path -LiteralPath $dir)) { $dlg.InitialDirectory = $dir }
        }
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $txtOutPdf.Text = $dlg.FileName
        }
    })

    $btnBrowser.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Filter = '実行ファイル (*.exe)|*.exe|すべてのファイル (*.*)|*.*'
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $txtBrowser.Text = $dlg.FileName
        }
    })

    $btnMmdc.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Filter = 'mmdc コマンド (*.cmd;*.bat;*.exe)|*.cmd;*.bat;*.exe|すべてのファイル (*.*)|*.*'
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $txtMmdc.Text = $dlg.FileName
        }
    })

    $btnMmdcHelp.Add_Click({
        if (-not $SuppressDialogs) {
            Show-MmdcHelpDialog
        }
    })

    $btnOpenOutDir.Add_Click({
        $outPath = $txtOutPdf.Text.Trim()
        if (-not [string]::IsNullOrWhiteSpace($outPath)) {
            $dir = [System.IO.Path]::GetDirectoryName($outPath)
            if ($dir -and (Test-Path -LiteralPath $dir)) {
                Start-Process explorer.exe -ArgumentList ("`"$dir`"")
            }
        }
    })

    $btnCancelPdf.Add_Click({
        $cancelState['Cancelled'] = $true
        & $appendLog 'キャンセル要求を受け付けました...'
    })

    $executePdfConvert = {
        if ($isBusy['Running']) { return }
        $inPath = $txtInMd.Text.Trim()
        $outPath = $txtOutPdf.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($inPath)) {
            if (-not $SuppressDialogs) {
                [System.Windows.Forms.MessageBox]::Show('入力 Markdown (.md) を指定してください。', $script:AppTitle, 'OK', 'Warning') | Out-Null
            }
            return
        }
        if ([string]::IsNullOrWhiteSpace($outPath)) {
            $outPath = [System.IO.Path]::ChangeExtension($inPath, '.pdf')
            $txtOutPdf.Text = $outPath
        }

        $isBusy['Running'] = $true
        $cancelState['Cancelled'] = $false
        $btnRunPdf.Enabled = $false
        $btnCancelPdf.Enabled = $true
        $txtLog.Clear()

        try {
            $cur = & $collectSettings
            Save-GuiSettings -Settings $cur

            $params = @{
                InputMd          = $inPath
                OutputPdf        = $outPath
                BrowserPath      = $cur['BrowserPath']
                MmdcPath         = $cur['MmdcPath']
                PaperSize        = $cur['PaperSize']
                BreakHeading     = $cur['BreakHeading']
                ImageBreakBefore = $cur['ImageBreakBefore']
                ImageBreakAfter  = $cur['ImageBreakAfter']
                Columns          = $cur['Columns']
                TilePaperSize    = $cur['TilePaperSize']
                SectionBreak             = $cur['SectionBreak']
                BookmarkXMm              = $cur['BookmarkXMm']
                FolderHierarchyBookmarks = $cur['FolderHierarchyBookmarks']
                LogCallback              = $appendLog
                CancelState      = $cancelState
            }
            $res = Invoke-MdToPdfConvert @params

            if (-not $SuppressDialogs) {
                $msg = "PDF 変換が完了しました。`r`n`r`n出力先: $($res.OutputPdf)`r`nページ数: $($res.InputPages) → $($res.OutputPages) (グリッド $($res.Grid))`r`nしおり: $($res.BookmarksFound) 件"
                [System.Windows.Forms.MessageBox]::Show($msg, $script:AppTitle, 'OK', 'Information') | Out-Null
            }
        } catch {
            & $appendLog ("エラー: " + $_.Exception.Message)
            if (-not $SuppressDialogs) {
                [System.Windows.Forms.MessageBox]::Show("変換中にエラーが発生しました:`r`n" + $_.Exception.Message, $script:AppTitle, 'OK', 'Error') | Out-Null
            }
        } finally {
            $isBusy['Running'] = $false
            $btnRunPdf.Enabled = $true
            $btnCancelPdf.Enabled = $false
        }
    }

    $btnRunPdf.Add_Click($executePdfConvert)

    # Tab 2 handlers
    $btnImgDir.Add_Click({
        $selected = $null
        try {
            $selected = [MdToPdfTool.ModernFolderPicker]::ShowDialog('画像ファイルを検索するフォルダを選択してください', $txtImgDir.Text.Trim())
        } catch {
            $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
            $dlg.Description = '画像ファイルを検索するフォルダを選択してください'
            if (-not [string]::IsNullOrWhiteSpace($txtImgDir.Text) -and (Test-Path -LiteralPath $txtImgDir.Text)) {
                $dlg.SelectedPath = $txtImgDir.Text
            }
            if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
                $selected = $dlg.SelectedPath
            }
        }
        if (-not [string]::IsNullOrWhiteSpace($selected)) {
            $txtImgDir.Text = $selected
            if ([string]::IsNullOrWhiteSpace($txtImgMd.Text)) {
                $txtImgMd.Text = Join-Path $selected 'images.md'
            }
        }
    })

    $btnImgMd.Add_Click({
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Filter = 'Markdown ファイル (*.md)|*.md'
        $dlg.FileName = if (-not [string]::IsNullOrWhiteSpace($txtImgMd.Text)) { [System.IO.Path]::GetFileName($txtImgMd.Text) } else { 'images.md' }
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $txtImgMd.Text = $dlg.FileName
        }
    })

    $runImageMdGen = {
        param([bool]$sendToPdfTab)
        $inDir = $txtImgDir.Text.Trim()
        $outMd = $txtImgMd.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($inDir) -or (-not (Test-Path -LiteralPath $inDir -PathType Container))) {
            if (-not $SuppressDialogs) {
                [System.Windows.Forms.MessageBox]::Show('有効な入力画像フォルダを指定してください。', $script:AppTitle, 'OK', 'Warning') | Out-Null
            }
            return
        }
        if ([string]::IsNullOrWhiteSpace($outMd)) {
            $outMd = Join-Path $inDir 'images.md'
            $txtImgMd.Text = $outMd
        }

        try {
            $res = Invoke-GenerateImageMarkdown -InputDir $inDir -OutputMd $outMd
            $summary = "Markdown を生成しました: $($res.OutputPath)`r`n画像ファイル数: $($res.ImageCount) 件 / フォルダ数: $($res.FolderCount)`r`n----------------------------------------`r`n"
            $txtImgPreview.Text = $summary + ($res.Markdown -replace "\r?\n", "`r`n")
            Save-GuiSettings -Settings (& $collectSettings)

            if ($sendToPdfTab -or $chkAutoPdf.Checked) {
                $txtInMd.Text = $res.OutputPath
                & $autoFillPdfPath $res.OutputPath
                $tabs.SelectedTab = $tabPdf
                if ($chkAutoPdf.Checked) {
                    & $executePdfConvert
                    return
                }
            }

            if (-not $SuppressDialogs) {
                [System.Windows.Forms.MessageBox]::Show("Markdown を生成しました。`r`n画像数: $($res.ImageCount) 件`r`n出力先: $($res.OutputPath)", $script:AppTitle, 'OK', 'Information') | Out-Null
            }
        } catch {
            $txtImgPreview.Text = 'エラー: ' + $_.Exception.Message
            if (-not $SuppressDialogs) {
                [System.Windows.Forms.MessageBox]::Show('生成エラー: ' + $_.Exception.Message, $script:AppTitle, 'OK', 'Error') | Out-Null
            }
        }
    }

    $btnGenMdOnly.Add_Click({ & $runImageMdGen $false })
    $btnGenAndSend.Add_Click({ & $runImageMdGen $true })

    # Tab 3 handlers (Merge Multiple MD)
    $getDefaultMergeOutPath = {
        param([string]$dirPath)
        $clean = $dirPath.TrimEnd('\', '/')
        $parent = [System.IO.Path]::GetDirectoryName($clean)
        $leaf = [System.IO.Path]::GetFileName($clean)
        if (-not [string]::IsNullOrWhiteSpace($parent) -and -not [string]::IsNullOrWhiteSpace($leaf)) {
            return (Join-Path $parent ($leaf + '_merged.md'))
        }
        return (Join-Path $dirPath 'merged.md')
    }

    $txtMergeDir.Add_DragEnter({
        param($s, $e)
        if ($e.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
            $e.Effect = [System.Windows.Forms.DragDropEffects]::Copy
        }
    })
    $txtMergeDir.Add_DragDrop({
        param($s, $e)
        $files = $e.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
        if ($files -and $files.Length -gt 0 -and (Test-Path -LiteralPath $files[0] -PathType Container)) {
            $txtMergeDir.Text = $files[0]
            $txtMergeOutMd.Text = & $getDefaultMergeOutPath $files[0]
        }
    })

    $btnMergeDir.Add_Click({
        $selected = $null
        try {
            $selected = [MdToPdfTool.ModernFolderPicker]::ShowDialog('結合する Markdown フォルダを選択してください（サブフォルダ含む）', $txtMergeDir.Text.Trim())
        } catch {
            $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
            $dlg.Description = '結合する Markdown フォルダを選択してください（サブフォルダ含む）'
            if (-not [string]::IsNullOrWhiteSpace($txtMergeDir.Text) -and (Test-Path -LiteralPath $txtMergeDir.Text)) {
                $dlg.SelectedPath = $txtMergeDir.Text
            }
            if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
                $selected = $dlg.SelectedPath
            }
        }
        if (-not [string]::IsNullOrWhiteSpace($selected)) {
            $txtMergeDir.Text = $selected
            if ([string]::IsNullOrWhiteSpace($txtMergeOutMd.Text)) {
                $txtMergeOutMd.Text = & $getDefaultMergeOutPath $selected
            }
        }
    })

    $btnMergeOutMd.Add_Click({
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Filter = 'Markdown ファイル (*.md)|*.md'
        $dlg.FileName = if (-not [string]::IsNullOrWhiteSpace($txtMergeOutMd.Text)) { [System.IO.Path]::GetFileName($txtMergeOutMd.Text) } else { 'merged.md' }
        if (-not [string]::IsNullOrWhiteSpace($txtMergeOutMd.Text)) {
            $dir = [System.IO.Path]::GetDirectoryName($txtMergeOutMd.Text)
            if ($dir -and (Test-Path -LiteralPath $dir)) { $dlg.InitialDirectory = $dir }
        }
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $txtMergeOutMd.Text = $dlg.FileName
        }
    })

    $runMergeMd = {
        param([bool]$sendToPdfTab)
        $inDir = $txtMergeDir.Text.Trim()
        $outMd = $txtMergeOutMd.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($inDir) -or (-not (Test-Path -LiteralPath $inDir -PathType Container))) {
            if (-not $SuppressDialogs) {
                [System.Windows.Forms.MessageBox]::Show('有効な入力 MD フォルダを指定してください。', $script:AppTitle, 'OK', 'Warning') | Out-Null
            }
            return
        }
        if ([string]::IsNullOrWhiteSpace($outMd)) {
            $outMd = & $getDefaultMergeOutPath $inDir
            $txtMergeOutMd.Text = $outMd
        }

        try {
            $res = Invoke-MergeMarkdownFolder -InputDir $inDir -OutputMd $outMd -ShiftInternalHeadings ([bool]$chkMergeShift.Checked) -RebaseRelativeImages ([bool]$chkMergeRebase.Checked)
            $fileListText = ($res.Files -join "`r`n  - ")
            if (-not [string]::IsNullOrWhiteSpace($fileListText)) { $fileListText = "  - " + $fileListText }
            $summary = "複数 MD を結合しました: $($res.OutputPath)`r`n対象ファイル数: $($res.FileCount) 件 / フォルダ数: $($res.FolderCount)`r`n結合順:`r`n$fileListText`r`n----------------------------------------`r`n"
            $txtMergePreview.Text = $summary + ($res.Markdown -replace "\r?\n", "`r`n")
            Save-GuiSettings -Settings (& $collectSettings)

            if ($sendToPdfTab -or $chkMergeAutoPdf.Checked) {
                $txtInMd.Text = $res.OutputPath
                & $autoFillPdfPath $res.OutputPath
                $tabs.SelectedTab = $tabPdf
                if ($chkMergeAutoPdf.Checked) {
                    & $executePdfConvert
                    return
                }
            }

            if (-not $SuppressDialogs) {
                [System.Windows.Forms.MessageBox]::Show("複数 MD を結合しました。`r`n対象ファイル数: $($res.FileCount) 件`r`n出力先: $($res.OutputPath)", $script:AppTitle, 'OK', 'Information') | Out-Null
            }
        } catch {
            $txtMergePreview.Text = 'エラー: ' + $_.Exception.Message
            if (-not $SuppressDialogs) {
                [System.Windows.Forms.MessageBox]::Show('結合エラー: ' + $_.Exception.Message, $script:AppTitle, 'OK', 'Error') | Out-Null
            }
        }
    }

    $btnMergeOnly.Add_Click({ & $runMergeMd $false })
    $btnMergeAndSend.Add_Click({ & $runMergeMd $true })


    $form.Add_FormClosing({
        Save-GuiSettings -Settings (& $collectSettings)
    })

    # WinForms のイベントハンドラーは関数のローカルスコープ外で実行されるため、
    # StrictMode でも参照できるよう UI の変数・ヘルパーをスクリプトスコープへ公開する。
    foreach ($uiName in @(
        'cancelState', 'isBusy', 'form', 'toolTip', 'tabs', 'tabPdf',
        'txtInMd', 'btnInMd', 'txtOutPdf', 'btnOutPdf', 'txtBrowser', 'btnBrowser',
        'txtMmdc', 'btnMmdc', 'btnMmdcHelp', 'cmbPaper', 'cmbBreak', 'chkImgBefore',
        'chkImgAfter', 'cmbCols', 'cmbTilePaper', 'chkSecBreak', 'txtBmX', 'chkFolderBm',
        'btnRunPdf', 'btnCancelPdf', 'btnOpenOutDir', 'txtLog', 'tabImg', 'txtImgDir',
        'btnImgDir', 'txtImgMd', 'btnImgMd', 'chkAutoPdf', 'btnGenMdOnly', 'btnGenAndSend',
        'txtImgPreview', 'tabMerge', 'txtMergeDir', 'btnMergeDir', 'txtMergeOutMd', 'btnMergeOutMd',
        'chkMergeShift', 'chkMergeRebase', 'chkMergeAutoPdf', 'btnMergeOnly', 'btnMergeAndSend', 'txtMergePreview',
        'tabHelp', 'txtHelp', 'mmdcHelpText', 'appendLog', 'collectSettings', 'autoFillPdfPath',
        'executePdfConvert', 'runImageMdGen', 'getDefaultMergeOutPath', 'runMergeMd'
    )) {
        Set-Variable -Scope Script -Name ('MdGuiUi_' + $uiName) -Value (Get-Variable -Name $uiName -ValueOnly)
        Set-Variable -Scope Script -Name $uiName -Value (Get-Variable -Name $uiName -ValueOnly)
    }

    if ($ReturnFormOnly) {
        $form.Tag = @{
            Tabs = $tabs; TabPdf = $tabPdf; TabImg = $tabImg; TabMerge = $tabMerge; TabHelp = $tabHelp
            ToolTip = $toolTip; BtnMmdcHelp = $btnMmdcHelp; HelpTextBox = $txtHelp
        }
        return $form
    }

    [void]$form.ShowDialog()
}

# レイアウト検証用: 画面を表示せずに Form を組み立てて返す
function New-MdToPdfGuiForm {
    [CmdletBinding()]
    param()
    return (Show-MdToPdfGui -ReturnFormOnly)
}

# ==============================================================================
# Entry Point
# ==============================================================================
if (-not $NoGui) {
    Show-MdToPdfGui
}
