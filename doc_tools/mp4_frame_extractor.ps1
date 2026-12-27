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

public class ModernFolderPickerMp4 {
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

Add-Type -TypeDefinition $folderPickerCs -Language CSharp -ReferencedAssemblies @("System.Windows.Forms")


$fastMp4Cs = @"
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

public class Mp4ExtractSummary {
    public int VideoCount;
    public int SampledCount;
    public int SavedCount;
    public int SkippedCount;
    public int ErrorCount;
    public bool Cancelled;
    public double ElapsedSec;
    public string CsvPath;
    public string LogPath;
    public string Message;
    public List<string> PdfFiles = new List<string>();
    public int PdfCount;
    public int AudioCount;
    public int TranscriptCount;
    public int AudioWarningCount;
    public List<string> AudioFiles = new List<string>();
    public List<string> TranscriptFiles = new List<string>();
}

public class FastMp4FrameExtractor {
    public const string ModePrev = "直前の保存画像と比較";
    public const string ModeAll = "保存済みの全画像と比較";
    public const string ExtractAuto = "自動（おすすめ）";
    public const string ExtractSeek = "入力シーク優先";
    public const string ExtractBatch = "一括デコード";
    public const string CsvHeader = "動画ファイル,連番,時刻,秒数,最大類似度(%),比較対象,判定,出力ファイル名";

    private static volatile bool cancelRequested = false;
    private static volatile int progressPercent = 0;
    private static volatile string progressText = "";
    private static volatile bool isRunning = false;
    private static Process currentProcess = null;
    private static readonly object processLock = new object();

    public static int ProgressPercent { get { return progressPercent; } }
    public static string ProgressText { get { string t = progressText; return t == null ? "" : t; } }
    public static bool IsRunning { get { return isRunning; } }
    public static bool IsCancelRequested { get { return cancelRequested; } }

    public static void RequestCancel() {
        cancelRequested = true;
        Mp4AudioTools.RequestCancel();
        lock (processLock) {
            KillProcess(currentProcess);
        }
    }

    public static void ResetCancel() {
        cancelRequested = false;
        Mp4AudioTools.ResetCancel();
    }

    private static void KillProcess(Process p) {
        if (p == null) return;
        try {
            if (!p.HasExited) p.Kill();
        } catch { }
    }

    // ===================== ffmpeg の検出 =====================
    public static string FindFfmpeg(string userPath, string scriptDir) {
        if (!string.IsNullOrEmpty(userPath)) {
            string u = userPath.Trim().Trim('"');
            if (u.Length > 0 && File.Exists(u)) return Path.GetFullPath(u);
        }
        if (!string.IsNullOrEmpty(scriptDir)) {
            string p1 = Path.Combine(scriptDir, "ffmpeg.exe");
            if (File.Exists(p1)) return p1;
            string p2 = Path.Combine(Path.Combine(scriptDir, "ffmpeg"), "ffmpeg.exe");
            if (File.Exists(p2)) return p2;
            string p3 = Path.Combine(Path.Combine(scriptDir, "bin"), "ffmpeg.exe");
            if (File.Exists(p3)) return p3;
        }
        string found = FindOnPath("ffmpeg.exe");
        if (found != null) return found;
        string[] common = new string[] { @"C:\ffmpeg\bin\ffmpeg.exe", @"C:\ffmpeg\ffmpeg.exe", @"C:\Program Files\ffmpeg\bin\ffmpeg.exe" };
        foreach (string c in common) {
            if (File.Exists(c)) return c;
        }
        return "";
    }

    private static string FindOnPath(string exeName) {
        string pathEnv = Environment.GetEnvironmentVariable("PATH");
        if (string.IsNullOrEmpty(pathEnv)) return null;
        string[] dirs = pathEnv.Split(Path.PathSeparator);
        foreach (string d in dirs) {
            string dir = d.Trim().Trim('"');
            if (dir.Length == 0) continue;
            try {
                string full = Path.Combine(dir, exeName);
                if (File.Exists(full)) return full;
            } catch { }
        }
        return null;
    }

    public static string FindFfprobe(string ffmpegPath) {
        if (!string.IsNullOrEmpty(ffmpegPath)) {
            try {
                string dir = Path.GetDirectoryName(ffmpegPath);
                if (!string.IsNullOrEmpty(dir)) {
                    string p = Path.Combine(dir, "ffprobe.exe");
                    if (File.Exists(p)) return p;
                }
            } catch { }
        }
        string found = FindOnPath("ffprobe.exe");
        return found == null ? "" : found;
    }

    // ===================== 類似度エンジン =====================
    private class FrameSig {
        public byte[] Gray;
        public byte[] R;
        public byte[] G;
        public byte[] B;
        public string Name;
    }

    private static FrameSig MakeSignature(Bitmap src) {
        FrameSig sig = new FrameSig();
        sig.Gray = new byte[4096];
        sig.R = new byte[4096];
        sig.G = new byte[4096];
        sig.B = new byte[4096];
        using (Bitmap small = new Bitmap(64, 64, PixelFormat.Format32bppArgb)) {
            using (Graphics g = Graphics.FromImage(small)) {
                g.InterpolationMode = InterpolationMode.HighQualityBilinear;
                g.PixelOffsetMode = PixelOffsetMode.Half;
                g.DrawImage(src, new Rectangle(0, 0, 64, 64), 0, 0, src.Width, src.Height, GraphicsUnit.Pixel);
            }
            BitmapData data = small.LockBits(new Rectangle(0, 0, 64, 64), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            try {
                int stride = data.Stride;
                byte[] buf = new byte[Math.Abs(stride) * 64];
                Marshal.Copy(data.Scan0, buf, 0, buf.Length);
                for (int y = 0; y < 64; y++) {
                    int row = y * stride;
                    for (int x = 0; x < 64; x++) {
                        int p = row + x * 4;
                        int b = buf[p];
                        int gg = buf[p + 1];
                        int r = buf[p + 2];
                        int idx = y * 64 + x;
                        sig.B[idx] = (byte)b;
                        sig.G[idx] = (byte)gg;
                        sig.R[idx] = (byte)r;
                        sig.Gray[idx] = (byte)((r * 299 + gg * 587 + b * 114) / 1000);
                    }
                }
            } finally {
                small.UnlockBits(data);
            }
        }
        return sig;
    }

    public static byte[] ToGray64(Bitmap src) {
        return MakeSignature(src).Gray;
    }

    private static double Pearson01(byte[] x, byte[] y) {
        int n = x.Length;
        double sx = 0, sy = 0;
        for (int i = 0; i < n; i++) { sx += x[i]; sy += y[i]; }
        double mx = sx / n, my = sy / n;
        double vx = 0, vy = 0, cov = 0;
        for (int i = 0; i < n; i++) {
            double dx = x[i] - mx;
            double dy = y[i] - my;
            vx += dx * dx;
            vy += dy * dy;
            cov += dx * dy;
        }
        // ほぼ平坦（単色やわずかなノイズのみ）かどうか。標準偏差 5 未満を平坦とみなす
        bool flatX = vx / n < 25.0;
        bool flatY = vy / n < 25.0;
        if (flatX && flatY) return 1.0 - Math.Abs(mx - my) / 255.0;
        if (flatX || flatY) {
            // 片方だけ平坦：もう片方も変化が小さければ平均の近さで評価し、模様があれば構造が違うので 0
            double otherVar = flatX ? vy / n : vx / n;
            if (otherVar < 100.0) return 1.0 - Math.Abs(mx - my) / 255.0;
            return 0.0;
        }
        double c = cov / Math.Sqrt(vx * vy);
        return c < 0 ? 0.0 : c;
    }

    private static double PixelSim(byte[] x, byte[] y) {
        long sum = 0;
        for (int i = 0; i < x.Length; i++) sum += Math.Abs(x[i] - y[i]);
        return 1.0 - (double)sum / x.Length / 255.0;
    }

    private static double[] BlockMeansColor(FrameSig s) {
        double[] m = new double[64 * 3];
        for (int by = 0; by < 8; by++) {
            for (int bx = 0; bx < 8; bx++) {
                double sr = 0, sg = 0, sb = 0;
                for (int y = 0; y < 8; y++) {
                    int row = (by * 8 + y) * 64 + bx * 8;
                    for (int x = 0; x < 8; x++) {
                        sr += s.R[row + x];
                        sg += s.G[row + x];
                        sb += s.B[row + x];
                    }
                }
                int bi = (by * 8 + bx) * 3;
                m[bi] = sr / 64.0;
                m[bi + 1] = sg / 64.0;
                m[bi + 2] = sb / 64.0;
            }
        }
        return m;
    }

    private static double SimilaritySig(FrameSig a, FrameSig b) {
        // グレースケール成分（画素差・構造相関）
        double grayPix = PixelSim(a.Gray, b.Gray);
        double grayCorr = Pearson01(a.Gray, b.Gray);
        // 色成分：明るさが近くても色が違う画面（例：赤と緑）を区別するため RGB 各チャンネルで評価
        double colorPix = (PixelSim(a.R, b.R) + PixelSim(a.G, b.G) + PixelSim(a.B, b.B)) / 3.0;
        double colorCorr = (Pearson01(a.R, b.R) + Pearson01(a.G, b.G) + Pearson01(a.B, b.B)) / 3.0;
        double[] ma = BlockMeansColor(a);
        double[] mb = BlockMeansColor(b);
        double bsum = 0;
        for (int i = 0; i < ma.Length; i++) bsum += Math.Abs(ma[i] - mb[i]);
        double colorBlk = 1.0 - bsum / ma.Length / 255.0;
        double score = 100.0 * (0.35 * colorPix + 0.40 * colorCorr + 0.25 * colorBlk);
        // 参考値（グレースケール）を組み合わせに含めなくても、構造は色チャンネル相関で評価済み
        if (grayPix >= 0.999999 && grayCorr >= 0.999999 && colorPix >= 0.999999) score = 100.0;
        if (score < 0) score = 0;
        if (score > 100) score = 100;
        return score;
    }

    public static double ComputeSimilarity(Bitmap a, Bitmap b) {
        if (a == null || b == null) throw new ArgumentNullException("比較する画像がありません。");
        return SimilaritySig(MakeSignature(a), MakeSignature(b));
    }

    // ===================== プロセス実行 =====================
    private class StderrCollector {
        public StringBuilder Sb = new StringBuilder();
        public void OnData(object sender, DataReceivedEventArgs e) {
            if (e.Data != null) {
                lock (Sb) {
                    if (Sb.Length < 20000) Sb.AppendLine(e.Data);
                }
            }
        }
        public override string ToString() {
            lock (Sb) { return Sb.ToString(); }
        }
    }

    private static Process StartProcess(string exe, string args, bool redirectStdout, StderrCollector err) {
        ProcessStartInfo psi = new ProcessStartInfo();
        psi.FileName = exe;
        psi.Arguments = args;
        psi.UseShellExecute = false;
        psi.CreateNoWindow = true;
        psi.RedirectStandardOutput = redirectStdout;
        psi.RedirectStandardError = true;
        Process p = new Process();
        p.StartInfo = psi;
        p.ErrorDataReceived += err.OnData;
        p.Start();
        p.BeginErrorReadLine();
        lock (processLock) {
            currentProcess = p;
            if (cancelRequested) KillProcess(p);
        }
        return p;
    }

    private static void FinishProcess(Process p) {
        try { p.WaitForExit(); } catch { }
        lock (processLock) {
            if (currentProcess == p) currentProcess = null;
        }
    }

    private static string Quote(string path) {
        return "\"" + path + "\"";
    }

    private static string Inv(double v) {
        return v.ToString("0.######", CultureInfo.InvariantCulture);
    }

    private static byte[] ReadExact(Stream s, int count, bool allowEofAtStart) {
        byte[] buf = new byte[count];
        int off = 0;
        while (off < count) {
            int n = s.Read(buf, off, count - off);
            if (n <= 0) {
                if (off == 0 && allowEofAtStart) return null;
                if (cancelRequested) return null;
                throw new IOException("ffmpeg の出力（BMPストリーム）が途中で終わりました。");
            }
            off += n;
        }
        return buf;
    }

    private static byte[] ReadNextBmp(Stream s) {
        byte[] head = ReadExact(s, 6, true);
        if (head == null) return null;
        if (head[0] != (byte)'B' || head[1] != (byte)'M') {
            throw new IOException("ffmpeg の出力が BMP 形式ではありません。");
        }
        int size = BitConverter.ToInt32(head, 2);
        if (size < 54 || size > 500000000) {
            throw new IOException("BMP のサイズが不正です: " + size.ToString(CultureInfo.InvariantCulture));
        }
        byte[] rest = ReadExact(s, size - 6, false);
        if (rest == null) return null;
        byte[] all = new byte[size];
        Buffer.BlockCopy(head, 0, all, 0, 6);
        Buffer.BlockCopy(rest, 0, all, 6, size - 6);
        return all;
    }

    private static Bitmap BitmapFromBytes(byte[] bytes) {
        using (MemoryStream ms = new MemoryStream(bytes, false)) {
            using (Bitmap tmp = new Bitmap(ms)) {
                return new Bitmap(tmp);
            }
        }
    }

    private static void Drain(Stream s) {
        byte[] buf = new byte[65536];
        try {
            while (s.Read(buf, 0, buf.Length) > 0) { }
        } catch { }
    }

    public static double GetDuration(string ffmpegPath, string videoPath) {
        string probe = FindFfprobe(ffmpegPath);
        if (probe.Length > 0) {
            try {
                StderrCollector err = new StderrCollector();
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = probe;
                psi.Arguments = "-v error -show_entries format=duration -of default=noprint_wrappers=1:nokey=1 " + Quote(videoPath);
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.RedirectStandardOutput = true;
                psi.RedirectStandardError = true;
                using (Process p = Process.Start(psi)) {
                    p.ErrorDataReceived += err.OnData;
                    p.BeginErrorReadLine();
                    string outText = p.StandardOutput.ReadToEnd();
                    p.WaitForExit();
                    double d;
                    if (double.TryParse(outText.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out d) && d > 0) return d;
                }
            } catch { }
        }
        StderrCollector err2 = new StderrCollector();
        Process p2 = StartProcess(ffmpegPath, "-hide_banner -i " + Quote(videoPath), false, err2);
        FinishProcess(p2);
        p2.Dispose();
        string text = err2.ToString();
        System.Text.RegularExpressions.Match m = System.Text.RegularExpressions.Regex.Match(text, @"Duration:\s*(\d+):(\d+):(\d+(?:\.\d+)?)");
        if (m.Success) {
            double h = double.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
            double mi = double.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture);
            double se = double.Parse(m.Groups[3].Value, CultureInfo.InvariantCulture);
            return h * 3600 + mi * 60 + se;
        }
        return -1;
    }

    // ===================== 画像保存 =====================
    private static ImageCodecInfo jpegCodec = null;
    private static ImageCodecInfo GetJpegCodec() {
        if (jpegCodec != null) return jpegCodec;
        foreach (ImageCodecInfo c in ImageCodecInfo.GetImageEncoders()) {
            if (c.MimeType == "image/jpeg") { jpegCodec = c; break; }
        }
        return jpegCodec;
    }

    private static void SaveFrame(Bitmap bmp, string path, string format, int quality) {
        if (format == "png") {
            bmp.Save(path, ImageFormat.Png);
            return;
        }
        ImageCodecInfo codec = GetJpegCodec();
        if (codec == null) {
            bmp.Save(path, ImageFormat.Jpeg);
            return;
        }
        using (EncoderParameters ep = new EncoderParameters(1)) {
            ep.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, (long)quality);
            bmp.Save(path, codec, ep);
        }
    }

    private static string CsvEscape(string s) {
        if (s == null) return "";
        if (s.IndexOf(',') >= 0 || s.IndexOf('"') >= 0 || s.IndexOf('\n') >= 0 || s.IndexOf('\r') >= 0) {
            return "\"" + s.Replace("\"", "\"\"") + "\"";
        }
        return s;
    }

    private static string FormatTime(double sec) {
        int total = (int)Math.Floor(sec + 1e-6);
        int hh = total / 3600;
        int mm = (total % 3600) / 60;
        int ss = total % 60;
        return hh.ToString("00", CultureInfo.InvariantCulture) + ":" + mm.ToString("00", CultureInfo.InvariantCulture) + ":" + ss.ToString("00", CultureInfo.InvariantCulture);
    }

    private static string FormatTimeName(double sec) {
        int total = (int)Math.Floor(sec + 1e-6);
        int hh = total / 3600;
        int mm = (total % 3600) / 60;
        int ss = total % 60;
        string h = hh < 100 ? hh.ToString("00", CultureInfo.InvariantCulture) : hh.ToString(CultureInfo.InvariantCulture);
        return h + "h" + mm.ToString("00", CultureInfo.InvariantCulture) + "m" + ss.ToString("00", CultureInfo.InvariantCulture) + "s";
    }

    private static string SanitizeName(string s) {
        char[] bad = Path.GetInvalidFileNameChars();
        StringBuilder sb = new StringBuilder();
        foreach (char c in s) {
            sb.Append(Array.IndexOf(bad, c) >= 0 ? '_' : c);
        }
        return sb.ToString();
    }

    // ===================== 1動画の処理状態 =====================
    private class VideoState {
        public string VideoPath;
        public string VideoLabel;
        public string BaseName;
        public string OutDir;
        public string Ext;
        public string Format;
        public int Quality;
        public double Threshold;
        public bool CompareAll;
        public double IntervalSec;
        public List<FrameSig> Saved = new List<FrameSig>();
        public List<string> CsvRows = new List<string>();
        public int Sampled = 0;
        public int SavedCount = 0;
        public int SkippedCount = 0;
        public bool WriteImages = true;
        public bool WritePdf = false;
        public int MaxWidthPx = 0;
        public int PdfQuality = 80;
        public List<PdfFrameItem> PdfFrames = new List<PdfFrameItem>();
        public List<string> PdfFiles = new List<string>();
    }

    private static void HandleFrame(VideoState st, Bitmap bmp, double t) {
        st.Sampled++;
        FrameSig sig = MakeSignature(bmp);
        double maxSim = -1;
        string bestName = "";
        if (st.Saved.Count > 0) {
            if (st.CompareAll) {
                foreach (FrameSig s in st.Saved) {
                    double v = SimilaritySig(sig, s);
                    if (v > maxSim) { maxSim = v; bestName = s.Name; }
                }
            } else {
                FrameSig last = st.Saved[st.Saved.Count - 1];
                maxSim = SimilaritySig(sig, last);
                bestName = last.Name;
            }
        }
        bool keep = st.Saved.Count == 0 || maxSim < st.Threshold;
        string outName = "";
        if (keep) {
            st.SavedCount++;
            string seq = st.SavedCount < 1000 ? st.SavedCount.ToString("000", CultureInfo.InvariantCulture) : st.SavedCount.ToString(CultureInfo.InvariantCulture);
            outName = st.BaseName + "_" + FormatTimeName(t) + "_" + seq + "." + st.Ext;
            string full = Path.Combine(st.OutDir, outName);
            Bitmap resized = FastPdfBookmarkWriter.ResizeForOutput(bmp, st.MaxWidthPx);
            Bitmap outBmp = resized != null ? resized : bmp;
            try {
                if (st.WriteImages) SaveFrame(outBmp, full, st.Format, st.Quality);
                if (st.WritePdf) {
                    // PDF には常に JPEG (DCTDecode) として埋め込む（個別画像が PNG でも）
                    st.PdfFrames.Add(FastPdfBookmarkWriter.MakePdfFrame(outBmp, t, st.SavedCount, null, st.PdfQuality, 0));
                }
            } finally {
                if (resized != null) resized.Dispose();
            }
            sig.Name = outName;
            st.Saved.Add(sig);
        } else {
            st.SkippedCount++;
        }
        string simText = st.Saved.Count == 0 || maxSim < 0 ? "" : maxSim.ToString("0.00", CultureInfo.InvariantCulture);
        if (st.Saved.Count > 0 && !keep) simText = maxSim.ToString("0.00", CultureInfo.InvariantCulture);
        if (keep && st.SavedCount == 1) { simText = ""; bestName = ""; }
        string judge = keep ? "保存" : "スキップ（類似）";
        string row = CsvEscape(st.VideoLabel) + "," + st.Sampled.ToString(CultureInfo.InvariantCulture) + "," + FormatTime(t) + "," +
            t.ToString("0.###", CultureInfo.InvariantCulture) + "," + simText + "," + CsvEscape(bestName) + "," + judge + "," + CsvEscape(outName);
        st.CsvRows.Add(row);
    }

    private static int ProcessBatch(VideoState st, string ffmpegPath) {
        string args = "-hide_banner -loglevel error -i " + Quote(st.VideoPath) + " -vf " + Quote("fps=1/" + Inv(st.IntervalSec)) + " -f image2pipe -vcodec bmp -";
        StderrCollector err = new StderrCollector();
        Process p = StartProcess(ffmpegPath, args, true, err);
        int frames = 0;
        try {
            Stream stdout = p.StandardOutput.BaseStream;
            while (!cancelRequested) {
                byte[] bmpBytes = ReadNextBmp(stdout);
                if (bmpBytes == null) break;
                double t = frames * st.IntervalSec;
                using (Bitmap bmp = BitmapFromBytes(bmpBytes)) {
                    HandleFrame(st, bmp, t);
                }
                frames++;
                progressText = st.VideoLabel + " : " + frames.ToString(CultureInfo.InvariantCulture) + " 枚目 (" + FormatTime(t) + ") 判定中";
            }
            if (cancelRequested) Drain(stdout);
        } finally {
            FinishProcess(p);
            int code = 0;
            try { code = p.ExitCode; } catch { }
            p.Dispose();
            if (!cancelRequested && frames == 0) {
                throw new InvalidOperationException("フレームを取得できませんでした: " + st.VideoPath + " " + err.ToString().Trim());
            }
            if (!cancelRequested && code != 0) {
                // 一部取得できていれば警告として続行（ログは呼び出し側）
                progressText = st.VideoLabel + " : ffmpeg 終了コード " + code.ToString(CultureInfo.InvariantCulture);
            }
        }
        return frames;
    }

    private static int ProcessSeek(VideoState st, string ffmpegPath) {
        double duration = GetDuration(ffmpegPath, st.VideoPath);
        if (duration <= 0) {
            throw new InvalidOperationException("動画の長さを取得できませんでした: " + st.VideoPath);
        }
        int frames = 0;
        int estimated = (int)Math.Ceiling(duration / st.IntervalSec);
        for (double t = 0; t < duration - 0.001; t += st.IntervalSec) {
            if (cancelRequested) break;
            string args = "-hide_banner -loglevel error -ss " + Inv(t) + " -i " + Quote(st.VideoPath) + " -frames:v 1 -f image2pipe -vcodec bmp -";
            StderrCollector err = new StderrCollector();
            Process p = StartProcess(ffmpegPath, args, true, err);
            byte[] bmpBytes = null;
            try {
                Stream stdout = p.StandardOutput.BaseStream;
                bmpBytes = ReadNextBmp(stdout);
                Drain(stdout);
            } finally {
                FinishProcess(p);
                p.Dispose();
            }
            if (cancelRequested) break;
            if (bmpBytes == null) continue;
            using (Bitmap bmp = BitmapFromBytes(bmpBytes)) {
                HandleFrame(st, bmp, t);
            }
            frames++;
            if (estimated > 0) {
                int pct = (int)(100.0 * frames / estimated);
                if (pct > 99) pct = 99;
            }
            progressText = st.VideoLabel + " : " + frames.ToString(CultureInfo.InvariantCulture) + " 枚目 (" + FormatTime(t) + ") 判定中";
        }
        if (!cancelRequested && frames == 0) {
            throw new InvalidOperationException("フレームを取得できませんでした: " + st.VideoPath);
        }
        return frames;
    }

    // ===================== 入力の列挙 =====================
    private static bool IsVideoExt(string ext) {
        string e = ext.ToLowerInvariant();
        return e == ".mp4" || e == ".mov" || e == ".mkv" || e == ".avi";
    }

    private static List<string> CollectVideos(string inputPath, bool includeSubfolders) {
        List<string> list = new List<string>();
        if (File.Exists(inputPath)) {
            list.Add(Path.GetFullPath(inputPath));
            return list;
        }
        if (!Directory.Exists(inputPath)) {
            throw new FileNotFoundException("入力のファイルまたはフォルダが見つかりません: " + inputPath);
        }
        SearchOption opt = includeSubfolders ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly;
        string[] files = Directory.GetFiles(inputPath, "*", opt);
        Array.Sort(files, StringComparer.OrdinalIgnoreCase);
        foreach (string f in files) {
            string name = Path.GetFileName(f);
            if (name.StartsWith("~$", StringComparison.Ordinal)) continue;
            if (IsVideoExt(Path.GetExtension(f))) list.Add(Path.GetFullPath(f));
        }
        return list;
    }

    private static void AppendLog(string logPath, string text) {
        File.AppendAllText(logPath, text, new UTF8Encoding(true));
    }

    // ===================== ヘッドレス入口 =====================
    public static string Extract(string inputPath, string outputDir, double intervalValue, string intervalUnit, double threshold, string compareMode, string extractMode, string imageFormat, int jpegQuality, string ffmpegPath, bool includeSubfolders) {
        Mp4ExtractSummary s = ExtractDetailed(inputPath, outputDir, intervalValue, intervalUnit, threshold, compareMode, extractMode, imageFormat, jpegQuality, ffmpegPath, includeSubfolders, "");
        return s.Message;
    }

    public static Mp4ExtractSummary ExtractDetailed(string inputPath, string outputDir, double intervalValue, string intervalUnit, double threshold, string compareMode, string extractMode, string imageFormat, int jpegQuality, string ffmpegPath, bool includeSubfolders, string scriptDir) {
        // 従来どおり個別画像のみ出力（PDF なし）
        Mp4PdfOptions legacy = new Mp4PdfOptions();
        legacy.OutputMode = FastPdfBookmarkWriter.OutImagesOnly;
        legacy.JpegQuality = jpegQuality;
        return ExtractDetailed(inputPath, outputDir, intervalValue, intervalUnit, threshold, compareMode, extractMode, imageFormat, jpegQuality, ffmpegPath, includeSubfolders, scriptDir, legacy);
    }

    // PDF 出力オプション付きのヘッドレス入口（NotebookLM 向けしおり付き PDF）
    public static string Extract(string inputPath, string outputDir, double intervalValue, string intervalUnit, double threshold, string compareMode, string extractMode, string imageFormat, int jpegQuality, string ffmpegPath, bool includeSubfolders, string outputMode, string paperSize, string orientation, int cols, int rows, int maxPages, double maxSizeMB, int maxWidthPx) {
        Mp4PdfOptions opt = new Mp4PdfOptions();
        if (!string.IsNullOrEmpty(outputMode)) opt.OutputMode = outputMode;
        if (!string.IsNullOrEmpty(paperSize)) opt.PaperSize = paperSize;
        if (!string.IsNullOrEmpty(orientation)) opt.Orientation = orientation;
        opt.Cols = cols;
        opt.Rows = rows;
        opt.MaxPages = maxPages;
        opt.MaxSizeMB = maxSizeMB;
        opt.MaxWidthPx = maxWidthPx;
        opt.JpegQuality = jpegQuality;
        Mp4ExtractSummary s = ExtractDetailed(inputPath, outputDir, intervalValue, intervalUnit, threshold, compareMode, extractMode, imageFormat, jpegQuality, ffmpegPath, includeSubfolders, "", opt);
        return s.Message;
    }

    public static Mp4ExtractSummary ExtractDetailed(string inputPath, string outputDir, double intervalValue, string intervalUnit, double threshold, string compareMode, string extractMode, string imageFormat, int jpegQuality, string ffmpegPath, bool includeSubfolders, string scriptDir, Mp4PdfOptions pdfOptions) {
        return ExtractDetailed(inputPath, outputDir, intervalValue, intervalUnit, threshold, compareMode, extractMode, imageFormat, jpegQuality, ffmpegPath, includeSubfolders, scriptDir, pdfOptions, null);
    }

    // 音声抽出・ローカル文字起こし付きの入口（audioOptions が null または両方オフなら従来どおり）
    public static string ExtractWithAudio(string inputPath, string outputDir, double intervalValue, string intervalUnit, double threshold, string compareMode, string extractMode, string imageFormat, int jpegQuality, string ffmpegPath, bool includeSubfolders, string outputMode, string paperSize, string orientation, int cols, int rows, int maxPages, double maxSizeMB, int maxWidthPx, Mp4AudioOptions audioOptions) {
        Mp4PdfOptions opt = new Mp4PdfOptions();
        if (!string.IsNullOrEmpty(outputMode)) opt.OutputMode = outputMode;
        if (!string.IsNullOrEmpty(paperSize)) opt.PaperSize = paperSize;
        if (!string.IsNullOrEmpty(orientation)) opt.Orientation = orientation;
        opt.Cols = cols;
        opt.Rows = rows;
        opt.MaxPages = maxPages;
        opt.MaxSizeMB = maxSizeMB;
        opt.MaxWidthPx = maxWidthPx;
        opt.JpegQuality = jpegQuality;
        Mp4ExtractSummary s = ExtractDetailed(inputPath, outputDir, intervalValue, intervalUnit, threshold, compareMode, extractMode, imageFormat, jpegQuality, ffmpegPath, includeSubfolders, "", opt, audioOptions);
        return s.Message;
    }

    public static Mp4ExtractSummary ExtractDetailed(string inputPath, string outputDir, double intervalValue, string intervalUnit, double threshold, string compareMode, string extractMode, string imageFormat, int jpegQuality, string ffmpegPath, bool includeSubfolders, string scriptDir, Mp4PdfOptions pdfOptions, Mp4AudioOptions audioOptions) {
        Stopwatch sw = Stopwatch.StartNew();
        isRunning = true;
        progressPercent = 0;
        progressText = "準備中";
        Mp4ExtractSummary sum = new Mp4ExtractSummary();
        try {
            if (string.IsNullOrEmpty(inputPath)) throw new ArgumentException("入力（動画ファイルまたはフォルダ）を指定してください。");
            if (string.IsNullOrEmpty(outputDir)) throw new ArgumentException("保存先フォルダを指定してください。");
            if (intervalValue <= 0 || double.IsNaN(intervalValue) || double.IsInfinity(intervalValue)) throw new ArgumentException("抽出間隔は 0 より大きい数値を指定してください。");
            if (threshold < 0 || threshold > 100) throw new ArgumentException("類似度しきい値は 0～100 の範囲で指定してください。");
            if (jpegQuality < 1 || jpegQuality > 100) throw new ArgumentException("JPEG品質は 1～100 の範囲で指定してください。");
            if (pdfOptions == null) pdfOptions = new Mp4PdfOptions();
            if (audioOptions == null) audioOptions = new Mp4AudioOptions();
            bool wantAudio = audioOptions.ExportAudio;
            bool wantTranscript = audioOptions.Transcribe;
            string whisperCli = "";
            string whisperModel = "";
            if (wantTranscript) {
                whisperCli = Mp4AudioTools.FindWhisperCli(audioOptions.WhisperCliPath, scriptDir);
                whisperModel = Mp4AudioTools.FindWhisperModel(audioOptions.WhisperModelPath, scriptDir);
            }
            if (pdfOptions.Cols < 1 || pdfOptions.Cols > 10) throw new ArgumentException("PDF の列数は 1～10 の整数で指定してください。");
            if (pdfOptions.Rows < 1 || pdfOptions.Rows > 10) throw new ArgumentException("PDF の行数は 1～10 の整数で指定してください。");
            if (pdfOptions.MaxPages < 0) throw new ArgumentException("1PDFあたりの最大ページ数は 0 以上の整数で指定してください。");
            if (pdfOptions.MaxSizeMB < 0) throw new ArgumentException("1PDFあたりの最大サイズ(MB)は 0 以上で指定してください。");
            if (pdfOptions.MaxWidthPx < 0) throw new ArgumentException("最大横幅(px)は 0 以上の整数で指定してください。");
            bool wantPdf = FastPdfBookmarkWriter.WantsPdf(pdfOptions.OutputMode);
            bool wantImages = FastPdfBookmarkWriter.WantsImages(pdfOptions.OutputMode);
            if (File.Exists(outputDir)) throw new IOException("保存先に同じ名前のファイルがあるため、フォルダを作成できません: " + outputDir);

            double intervalSec = intervalValue;
            if (intervalUnit != null && intervalUnit.Trim() == "分") intervalSec = intervalValue * 60.0;
            if (intervalSec < 0.001) throw new ArgumentException("抽出間隔が小さすぎます。");

            string ff = FindFfmpeg(ffmpegPath, scriptDir);
            if (string.IsNullOrEmpty(ff)) {
                throw new FileNotFoundException("ffmpeg.exe が見つかりません。ffmpeg をインストールして PATH を通すか、スクリプトと同じフォルダに ffmpeg.exe を置くか、画面の「ffmpeg.exe」欄で場所を指定してください。");
            }

            bool compareAll = compareMode != null && compareMode.Trim() == ModeAll;
            string mode = extractMode == null ? ExtractAuto : extractMode.Trim();
            bool useSeek;
            if (mode == ExtractSeek || mode.StartsWith("入力シーク優先", StringComparison.Ordinal)) useSeek = true;
            else if (mode == ExtractBatch || mode.StartsWith("一括デコード", StringComparison.Ordinal)) useSeek = false;
            else useSeek = intervalSec >= 30.0;

            string fmt = (imageFormat == null ? "jpg" : imageFormat.Trim().ToLowerInvariant().TrimStart('.'));
            if (fmt == "jpeg") fmt = "jpg";
            if (fmt != "jpg" && fmt != "png") throw new ArgumentException("出力形式は jpg または png を指定してください。");

            if (!Directory.Exists(outputDir)) Directory.CreateDirectory(outputDir);
            List<string> videos = CollectVideos(inputPath, includeSubfolders);
            if (videos.Count == 0) {
                sum.Message = "対象の動画ファイル（.mp4 / .mov / .mkv / .avi）が見つかりませんでした。";
                progressText = sum.Message;
                return sum;
            }

            string logPath = Path.Combine(outputDir, "process_log.txt");
            string csvPath = Path.Combine(outputDir, "extracted_frames.csv");
            sum.LogPath = logPath;
            sum.CsvPath = csvPath;
            string startStamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
            StringBuilder logHead = new StringBuilder();
            logHead.Append("=== MP4フレーム抽出ツール 処理ログ (" + startStamp + ") ===\r\n");
            logHead.Append("入力: " + inputPath + "\r\n");
            logHead.Append("保存先: " + outputDir + "\r\n");
            logHead.Append("ffmpeg: " + ff + "\r\n");
            logHead.Append("抽出間隔: " + Inv(intervalValue) + " " + (intervalUnit == null ? "秒" : intervalUnit) + " (" + Inv(intervalSec) + " 秒)\r\n");
            logHead.Append("類似度しきい値: " + Inv(threshold) + " %\r\n");
            logHead.Append("比較方法: " + (compareAll ? ModeAll : ModePrev) + "\r\n");
            logHead.Append("抽出方式: " + mode + " -> " + (useSeek ? "入力シーク" : "一括デコード") + "\r\n");
            logHead.Append("出力形式: " + fmt + (fmt == "jpg" ? " (品質 " + jpegQuality.ToString(CultureInfo.InvariantCulture) + ")" : "") + "\r\n");
            logHead.Append("出力モード: " + (pdfOptions.OutputMode == null ? "" : pdfOptions.OutputMode) + "\r\n");
            if (wantPdf) {
                logHead.Append("PDF: 用紙 " + pdfOptions.PaperSize + " " + pdfOptions.Orientation + " / " + pdfOptions.Cols.ToString(CultureInfo.InvariantCulture) + "列 x " + pdfOptions.Rows.ToString(CultureInfo.InvariantCulture) + "行 / 最大ページ数 " + pdfOptions.MaxPages.ToString(CultureInfo.InvariantCulture) + " / 最大サイズ " + Inv(pdfOptions.MaxSizeMB) + " MB / PDF内JPEG品質 " + pdfOptions.JpegQuality.ToString(CultureInfo.InvariantCulture) + "\r\n");
            }
            logHead.Append("最大横幅(px): " + (pdfOptions.MaxWidthPx > 0 ? pdfOptions.MaxWidthPx.ToString(CultureInfo.InvariantCulture) : "0 (元の解像度のまま)") + "\r\n");
            if (wantAudio || wantTranscript) {
                logHead.Append("音声ファイル書き出し: " + (wantAudio ? ("する (" + (audioOptions.IsWav() ? "wav 16kHz モノラル" : "mp3 128kbps") + ")") : "しない") + "\r\n");
                logHead.Append("ローカル文字起こし (whisper.cpp): " + (wantTranscript ? "する" : "しない") + "\r\n");
                if (wantTranscript) {
                    logHead.Append("whisper-cli: " + (whisperCli.Length > 0 ? whisperCli : "(見つかりません)") + "\r\n");
                    logHead.Append("モデル: " + (whisperModel.Length > 0 ? whisperModel : "(見つかりません)") + "\r\n");
                    logHead.Append("言語: " + audioOptions.Language + " / スレッド数: " + (audioOptions.Threads > 0 ? audioOptions.Threads.ToString(CultureInfo.InvariantCulture) : "自動") + " / SRT保存: " + (audioOptions.SaveSrt ? "する" : "しない") + "\r\n");
                }
            }
            logHead.Append("対象動画数: " + videos.Count.ToString(CultureInfo.InvariantCulture) + " 件\r\n\r\n");
            File.WriteAllText(logPath, logHead.ToString(), new UTF8Encoding(true));

            StringBuilder csv = new StringBuilder();
            csv.Append(CsvHeader + "\r\n");
            bool folderInput = Directory.Exists(inputPath);
            string inputRoot = folderInput ? Path.GetFullPath(inputPath).TrimEnd('\\', '/') : "";
            HashSet<string> usedBase = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            for (int vi = 0; vi < videos.Count; vi++) {
                if (cancelRequested) { sum.Cancelled = true; break; }
                string video = videos[vi];
                progressPercent = (int)(100.0 * vi / videos.Count);
                VideoState st = new VideoState();
                st.VideoPath = video;
                st.OutDir = outputDir;
                st.Format = fmt;
                st.Ext = fmt;
                st.Quality = jpegQuality;
                st.Threshold = threshold;
                st.CompareAll = compareAll;
                st.IntervalSec = intervalSec;
                st.WriteImages = wantImages;
                st.WritePdf = wantPdf;
                st.MaxWidthPx = pdfOptions.MaxWidthPx;
                st.PdfQuality = jpegQuality;
                string baseName = SanitizeName(Path.GetFileNameWithoutExtension(video));
                string label = Path.GetFileName(video);
                if (folderInput) {
                    string rel = video.Substring(Math.Min(video.Length, inputRoot.Length)).TrimStart('\\', '/');
                    label = rel;
                    string relDir = Path.GetDirectoryName(rel);
                    if (!string.IsNullOrEmpty(relDir)) {
                        baseName = SanitizeName(relDir.Replace('\\', '_').Replace('/', '_')) + "_" + baseName;
                    }
                }
                string unique = baseName;
                int dup = 2;
                while (usedBase.Contains(unique)) {
                    unique = baseName + "_" + dup.ToString(CultureInfo.InvariantCulture);
                    dup++;
                }
                usedBase.Add(unique);
                st.BaseName = unique;
                st.VideoLabel = label;
                progressText = "処理中 (" + (vi + 1).ToString(CultureInfo.InvariantCulture) + " / " + videos.Count.ToString(CultureInfo.InvariantCulture) + "): " + label;

                Stopwatch vsw = Stopwatch.StartNew();
                try {
                    if (useSeek) ProcessSeek(st, ff);
                    else ProcessBatch(st, ff);
                    sum.VideoCount++;
                    AppendLog(logPath, "[" + label + "] 抽出 " + st.Sampled + " 枚 / 保存 " + st.SavedCount + " 枚 / スキップ " + st.SkippedCount + " 枚 (" + vsw.Elapsed.TotalSeconds.ToString("0.00", CultureInfo.InvariantCulture) + " 秒)\r\n");
                } catch (Exception ex) {
                    if (cancelRequested) {
                        sum.Cancelled = true;
                    } else {
                        sum.ErrorCount++;
                        AppendLog(logPath, "[" + label + "] エラー: " + ex.Message + "\r\n");
                    }
                }
                if (wantPdf && st.PdfFrames.Count > 0) {
                    try {
                        progressText = st.VideoLabel + " : しおり付きPDFを作成中 (" + st.PdfFrames.Count.ToString(CultureInfo.InvariantCulture) + " 枚)";
                        List<string> pdfs = FastPdfBookmarkWriter.WritePdfFiles(outputDir, st.BaseName, st.PdfFrames, pdfOptions, st.BaseName);
                        st.PdfFiles.AddRange(pdfs);
                        foreach (string pf in pdfs) {
                            sum.PdfFiles.Add(pf);
                            FileInfo fi = new FileInfo(pf);
                            AppendLog(logPath, "[" + label + "] PDF出力: " + Path.GetFileName(pf) + " (" + (fi.Length / 1024.0 / 1024.0).ToString("0.00", CultureInfo.InvariantCulture) + " MB)\r\n");
                        }
                    } catch (Exception pex) {
                        sum.ErrorCount++;
                        AppendLog(logPath, "[" + label + "] PDF出力エラー: " + pex.Message + "\r\n");
                    }
                    st.PdfFrames.Clear();
                }
                if ((wantAudio || wantTranscript) && !cancelRequested) {
                    ProcessAudioForVideo(st, ff, outputDir, audioOptions, wantAudio, wantTranscript, whisperCli, whisperModel, logPath, sum);
                }
                foreach (string row in st.CsvRows) csv.Append(row + "\r\n");
                sum.SampledCount += st.Sampled;
                sum.SavedCount += st.SavedCount;
                sum.SkippedCount += st.SkippedCount;
                if (cancelRequested) { sum.Cancelled = true; break; }
            }

            File.WriteAllText(csvPath, csv.ToString(), new UTF8Encoding(true));
            sw.Stop();
            sum.ElapsedSec = sw.Elapsed.TotalSeconds;
            string endStamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
            AppendLog(logPath, "\r\n=== " + (sum.Cancelled ? "キャンセル" : "処理完了") + " (" + endStamp + ") ===\r\n" +
                "動画: " + sum.VideoCount + " 件 / エラー: " + sum.ErrorCount + " 件 / 抽出: " + sum.SampledCount + " 枚 / 保存: " + sum.SavedCount + " 枚 / スキップ: " + sum.SkippedCount + " 枚 / 所要 " + sum.ElapsedSec.ToString("0.00", CultureInfo.InvariantCulture) + " 秒\r\n");
            if (wantAudio || wantTranscript) {
                AppendLog(logPath, "音声ファイル: " + sum.AudioCount.ToString(CultureInfo.InvariantCulture) + " 件 / 文字起こし: " + sum.TranscriptCount.ToString(CultureInfo.InvariantCulture) + " 件 / 音声関連の警告: " + sum.AudioWarningCount.ToString(CultureInfo.InvariantCulture) + " 件\r\n");
            }
            sum.PdfCount = sum.PdfFiles.Count;
            string audioLine = "";
            if (wantAudio) audioLine += "\n音声ファイル: " + sum.AudioCount.ToString(CultureInfo.InvariantCulture) + " 件";
            if (wantTranscript) audioLine += "\n文字起こし: " + sum.TranscriptCount.ToString(CultureInfo.InvariantCulture) + " 件";
            if ((wantAudio || wantTranscript) && sum.AudioWarningCount > 0) audioLine += "\n音声関連の警告: " + sum.AudioWarningCount.ToString(CultureInfo.InvariantCulture) + " 件（処理ログを確認してください）";
            string pdfLine = "";
            if (wantPdf) {
                pdfLine = "\nPDF: " + sum.PdfCount.ToString(CultureInfo.InvariantCulture) + " ファイル";
                int shown = 0;
                foreach (string pf in sum.PdfFiles) {
                    if (shown >= 5) { pdfLine += "\n  ..."; break; }
                    pdfLine += "\n  " + Path.GetFileName(pf);
                    shown++;
                }
            }
            sum.Message = (sum.Cancelled ? "キャンセルしました。" : "処理が完了しました。") +
                "\n動画数: " + sum.VideoCount + " 件" + (sum.ErrorCount > 0 ? "（エラー " + sum.ErrorCount + " 件）" : "") +
                "\n抽出フレーム数: " + sum.SampledCount + " 枚" +
                "\n保存: " + sum.SavedCount + " 枚 / スキップ（類似）: " + sum.SkippedCount + " 枚" + pdfLine + audioLine +
                "\n所要時間: " + sum.ElapsedSec.ToString("0.00", CultureInfo.InvariantCulture) + " 秒" +
                "\n一覧CSV: " + csvPath +
                "\n処理ログ: " + logPath +
                "\n保存先: " + outputDir;
            progressPercent = sum.Cancelled ? progressPercent : 100;
            progressText = sum.Cancelled ? "キャンセルしました。" : "完了しました。";
            return sum;
        } finally {
            isRunning = false;
        }
    }

    // 1本の動画について音声書き出しとローカル文字起こしを行う（失敗しても警告ログのみで続行）
    private static void ProcessAudioForVideo(VideoState st, string ff, string outputDir, Mp4AudioOptions ao, bool wantAudio, bool wantTranscript, string whisperCli, string whisperModel, string logPath, Mp4ExtractSummary sum) {
        string label = st.VideoLabel;
        try {
            if (wantAudio) {
                bool wav = ao.IsWav();
                string ext = wav ? ".wav" : ".mp3";
                string audioPath = Path.Combine(outputDir, st.BaseName + ext);
                progressText = label + " : 音声ファイルを書き出し中 (" + (wav ? "wav" : "mp3") + ")";
                Mp4AudioResult ar = Mp4AudioTools.ExtractAudio(ff, st.VideoPath, audioPath, wav ? "wav" : "mp3");
                if (ar.Cancelled) {
                    sum.Cancelled = true;
                    AppendLog(logPath, "[" + label + "] 音声書き出しをキャンセルしました\r\n");
                    return;
                } else if (ar.NoAudio) {
                    sum.AudioWarningCount++;
                    AppendLog(logPath, "[" + label + "] 警告: 音声ストリームがないため音声抽出をスキップしました\r\n");
                } else if (ar.Ok) {
                    sum.AudioCount++;
                    sum.AudioFiles.Add(audioPath);
                    FileInfo fi = new FileInfo(audioPath);
                    AppendLog(logPath, "[" + label + "] 音声出力: " + Path.GetFileName(audioPath) + " (" + (fi.Length / 1024.0).ToString("0.0", CultureInfo.InvariantCulture) + " KB)\r\n");
                } else {
                    sum.AudioWarningCount++;
                    AppendLog(logPath, "[" + label + "] 警告: " + ar.Message + "\r\n");
                }
            }
            if (wantTranscript && !cancelRequested) {
                if (whisperCli.Length == 0 || whisperModel.Length == 0) {
                    sum.AudioWarningCount++;
                    AppendLog(logPath, "[" + label + "] 警告: whisper-cli またはモデル(.bin)が見つからないため文字起こしをスキップしました\r\n");
                    return;
                }
                progressText = label + " : ローカル文字起こし中 (whisper.cpp)";
                Mp4TranscribeResult tr = Mp4AudioTools.RunWhisperTranscribe(ff, whisperCli, whisperModel, st.VideoPath, outputDir, st.BaseName, ao.Language, ao.Threads, ao.SaveSrt);
                if (tr.Cancelled) {
                    sum.Cancelled = true;
                    AppendLog(logPath, "[" + label + "] 文字起こしをキャンセルしました\r\n");
                } else if (tr.NoAudio) {
                    sum.AudioWarningCount++;
                    AppendLog(logPath, "[" + label + "] 警告: 音声ストリームがないため文字起こしをスキップしました\r\n");
                } else if (tr.Ok) {
                    sum.TranscriptCount++;
                    sum.TranscriptFiles.Add(tr.TranscriptPath);
                    string srtInfo = tr.SrtPath.Length > 0 ? " / SRT: " + Path.GetFileName(tr.SrtPath) : "";
                    AppendLog(logPath, "[" + label + "] 文字起こし出力: " + Path.GetFileName(tr.TranscriptPath) + " (発言 " + tr.SegmentCount.ToString(CultureInfo.InvariantCulture) + " 件)" + srtInfo + "\r\n");
                } else {
                    sum.AudioWarningCount++;
                    AppendLog(logPath, "[" + label + "] 警告: " + tr.Message + "\r\n");
                }
            }
        } catch (Exception ex) {
            if (cancelRequested) {
                sum.Cancelled = true;
            } else {
                sum.AudioWarningCount++;
                AppendLog(logPath, "[" + label + "] 警告: 音声処理でエラー: " + ex.Message + "\r\n");
            }
        }
    }
}

// ===================== 音声抽出・ローカル文字起こし（完全オフライン / whisper.cpp） =====================
public class Mp4AudioOptions {
    public bool ExportAudio = false;
    public string AudioFormat = "mp3";
    public bool Transcribe = false;
    public string WhisperCliPath = "";
    public string WhisperModelPath = "";
    public string Language = "ja";
    public int Threads = 0;
    public bool SaveSrt = true;

    public Mp4AudioOptions() { }

    public bool IsWav() {
        if (AudioFormat == null) return false;
        return AudioFormat.Trim().ToLowerInvariant().StartsWith("wav");
    }
}

public class Mp4AudioResult {
    public bool Ok = false;
    public bool NoAudio = false;
    public bool Cancelled = false;
    public string Message = "";
    public string OutputPath = "";
}

public class Mp4TranscribeResult {
    public bool Ok = false;
    public bool NoAudio = false;
    public bool Cancelled = false;
    public string Message = "";
    public string TranscriptPath = "";
    public string SrtPath = "";
    public int SegmentCount = 0;
}

public class Mp4AudioTools {
    private static volatile bool cancelRequested = false;
    private static Process currentProcess = null;
    private static readonly object processLock = new object();

    public static bool IsCancelRequested { get { return cancelRequested; } }

    public static void RequestCancel() {
        cancelRequested = true;
        lock (processLock) {
            KillProcess(currentProcess);
        }
    }

    public static void ResetCancel() {
        cancelRequested = false;
    }

    private static void KillProcess(Process p) {
        if (p == null) return;
        try {
            if (!p.HasExited) p.Kill();
        } catch { }
    }

    private static string Quote(string path) {
        return "\"" + path + "\"";
    }

    private static string FindOnPath(string exeName) {
        string pathEnv = Environment.GetEnvironmentVariable("PATH");
        if (string.IsNullOrEmpty(pathEnv)) return null;
        string[] dirs = pathEnv.Split(Path.PathSeparator);
        foreach (string d in dirs) {
            string dir = d.Trim().Trim('"');
            if (dir.Length == 0) continue;
            try {
                string full = Path.Combine(dir, exeName);
                if (File.Exists(full)) return full;
            } catch { }
        }
        return null;
    }

    // whisper-cli.exe / main.exe の検出（指定パス > スクリプトと同じフォルダ > PATH）
    public static string FindWhisperCli(string userPath, string scriptDir) {
        if (!string.IsNullOrEmpty(userPath)) {
            string u = userPath.Trim().Trim('"');
            if (u.Length > 0 && File.Exists(u)) return Path.GetFullPath(u);
        }
        string[] names = new string[] { "whisper-cli.exe", "main.exe", "whisper-cli", "whisper" };
        if (!string.IsNullOrEmpty(scriptDir)) {
            foreach (string n in names) {
                string p = Path.Combine(scriptDir, n);
                if (File.Exists(p)) return p;
            }
        }
        foreach (string n in names) {
            string found = FindOnPath(n);
            if (found != null) return found;
        }
        return "";
    }

    // モデル ggml-*.bin の検出（指定パス > スクリプトと同じフォルダ > models サブフォルダ）
    public static string FindWhisperModel(string userPath, string scriptDir) {
        if (!string.IsNullOrEmpty(userPath)) {
            string u = userPath.Trim().Trim('"');
            if (u.Length > 0 && File.Exists(u)) return Path.GetFullPath(u);
        }
        if (string.IsNullOrEmpty(scriptDir) || !Directory.Exists(scriptDir)) return "";
        string[] dirs = new string[] { scriptDir, Path.Combine(scriptDir, "models") };
        foreach (string d in dirs) {
            try {
                if (!Directory.Exists(d)) continue;
                string[] files = Directory.GetFiles(d, "ggml-*.bin");
                if (files.Length > 0) {
                    Array.Sort(files, StringComparer.OrdinalIgnoreCase);
                    return files[0];
                }
            } catch { }
        }
        return "";
    }

    private class ProcResult {
        public int ExitCode = -1;
        public string StdOut = "";
        public string StdErr = "";
        public bool Cancelled = false;
        public string StartError = "";
    }

    private static ProcResult RunProcess(string exe, string args) {
        ProcResult r = new ProcResult();
        ProcessStartInfo psi = new ProcessStartInfo();
        psi.FileName = exe;
        psi.Arguments = args;
        psi.UseShellExecute = false;
        psi.CreateNoWindow = true;
        psi.RedirectStandardOutput = true;
        psi.RedirectStandardError = true;
        psi.StandardOutputEncoding = new UTF8Encoding(false);
        psi.StandardErrorEncoding = new UTF8Encoding(false);
        Process p = new Process();
        p.StartInfo = psi;
        StringBuilder so = new StringBuilder();
        StringBuilder se = new StringBuilder();
        p.OutputDataReceived += delegate(object sender, DataReceivedEventArgs e) {
            if (e.Data != null) { lock (so) { so.AppendLine(e.Data); } }
        };
        p.ErrorDataReceived += delegate(object sender, DataReceivedEventArgs e) {
            if (e.Data != null) { lock (se) { if (se.Length < 200000) se.AppendLine(e.Data); } }
        };
        try {
            p.Start();
        } catch (Exception ex) {
            r.StartError = ex.Message;
            p.Dispose();
            return r;
        }
        p.BeginOutputReadLine();
        p.BeginErrorReadLine();
        lock (processLock) {
            currentProcess = p;
            if (cancelRequested) KillProcess(p);
        }
        try {
            // 時間制限付きで待ち、キャンセル時に子プロセスが残っても固まらないようにする
            while (!p.WaitForExit(200)) {
                if (cancelRequested) KillProcess(p);
            }
        } catch { }
        try { p.CancelOutputRead(); } catch { }
        try { p.CancelErrorRead(); } catch { }
        lock (processLock) {
            if (currentProcess == p) currentProcess = null;
        }
        try { r.ExitCode = p.ExitCode; } catch { r.ExitCode = -1; }
        r.Cancelled = cancelRequested;
        lock (so) { r.StdOut = so.ToString(); }
        lock (se) { r.StdErr = se.ToString(); }
        p.Dispose();
        return r;
    }

    private static string Tail(string s, int max) {
        if (s == null) return "";
        s = s.Trim();
        if (s.Length <= max) return s;
        return s.Substring(s.Length - max);
    }

    // 音声ストリームの有無（ffmpeg -i の情報から Audio: を探す）。判定できないときは true を返し、実際の変換結果で判断する。
    public static bool HasAudioStream(string ffmpegPath, string videoPath) {
        ProcResult r = RunProcess(ffmpegPath, "-hide_banner -i " + Quote(videoPath));
        if (r.StartError.Length > 0) return true;
        string text = r.StdErr + "\n" + r.StdOut;
        if (text.IndexOf("Audio:", StringComparison.OrdinalIgnoreCase) >= 0) return true;
        if (text.IndexOf("Video:", StringComparison.OrdinalIgnoreCase) >= 0 || text.IndexOf("Duration:", StringComparison.OrdinalIgnoreCase) >= 0) return false;
        return true;
    }

    public static string GetDurationText(string ffmpegPath, string videoPath) {
        ProcResult r = RunProcess(ffmpegPath, "-hide_banner -i " + Quote(videoPath));
        System.Text.RegularExpressions.Match m = System.Text.RegularExpressions.Regex.Match(r.StdErr, @"Duration:\s*(\d+):(\d+):(\d+)(?:\.\d+)?");
        if (!m.Success) return "";
        return m.Groups[1].Value.PadLeft(2, '0') + ":" + m.Groups[2].Value.PadLeft(2, '0') + ":" + m.Groups[3].Value.PadLeft(2, '0');
    }

    private static bool LooksLikeNoAudio(string err) {
        if (err == null) return false;
        return err.IndexOf("does not contain any stream", StringComparison.OrdinalIgnoreCase) >= 0
            || err.IndexOf("matches no streams", StringComparison.OrdinalIgnoreCase) >= 0
            || err.IndexOf("Output file does not contain any stream", StringComparison.OrdinalIgnoreCase) >= 0;
    }

    // 音声ファイルの書き出し。format: "mp3" または "wav"（先頭一致で判定）
    public static Mp4AudioResult ExtractAudio(string ffmpegPath, string videoPath, string outputPath, string format) {
        Mp4AudioResult res = new Mp4AudioResult();
        res.OutputPath = outputPath;
        if (cancelRequested) { res.Cancelled = true; res.Message = "キャンセルされました。"; return res; }
        if (!HasAudioStream(ffmpegPath, videoPath)) {
            res.NoAudio = true;
            res.Message = "音声ストリームがありません。";
            return res;
        }
        bool wav = format != null && format.Trim().ToLowerInvariant().StartsWith("wav");
        string dir = Path.GetDirectoryName(outputPath);
        if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
        ProcResult r;
        if (wav) {
            r = RunProcess(ffmpegPath, "-hide_banner -loglevel error -y -i " + Quote(videoPath) + " -vn -ac 1 -ar 16000 -c:a pcm_s16le " + Quote(outputPath));
        } else {
            r = RunProcess(ffmpegPath, "-hide_banner -loglevel error -y -i " + Quote(videoPath) + " -vn -c:a libmp3lame -b:a 128k " + Quote(outputPath));
            if (r.ExitCode != 0 && !r.Cancelled && r.StdErr.IndexOf("libmp3lame", StringComparison.OrdinalIgnoreCase) >= 0) {
                r = RunProcess(ffmpegPath, "-hide_banner -loglevel error -y -i " + Quote(videoPath) + " -vn -c:a mp3 -b:a 128k " + Quote(outputPath));
            }
        }
        if (r.Cancelled) { res.Cancelled = true; res.Message = "キャンセルされました。"; TryDelete(outputPath); return res; }
        if (r.StartError.Length > 0) { res.Message = "ffmpeg を起動できませんでした: " + r.StartError; return res; }
        if (r.ExitCode != 0 || !File.Exists(outputPath) || new FileInfo(outputPath).Length == 0) {
            TryDelete(outputPath);
            if (LooksLikeNoAudio(r.StdErr)) {
                res.NoAudio = true;
                res.Message = "音声ストリームがありません。";
            } else {
                res.Message = "音声の書き出しに失敗しました (終了コード " + r.ExitCode.ToString(CultureInfo.InvariantCulture) + "): " + Tail(r.StdErr, 400);
            }
            return res;
        }
        res.Ok = true;
        res.Message = "OK";
        return res;
    }

    // whisper.cpp 用の 16kHz モノラル PCM WAV を作る
    public static Mp4AudioResult MakeWhisperWav(string ffmpegPath, string videoPath, string wavPath) {
        return ExtractAudio(ffmpegPath, videoPath, wavPath, "wav");
    }

    private static void TryDelete(string path) {
        try {
            if (!string.IsNullOrEmpty(path) && File.Exists(path)) File.Delete(path);
        } catch { }
    }

    private static string FormatHms(string h, string m, string s) {
        int hh = int.Parse(h, CultureInfo.InvariantCulture);
        return hh.ToString("00", CultureInfo.InvariantCulture) + ":" + m.PadLeft(2, '0') + ":" + s.PadLeft(2, '0');
    }

    private static bool IsAllDigits(string s) {
        if (string.IsNullOrEmpty(s)) return false;
        for (int k = 0; k < s.Length; k++) {
            if (s[k] < '0' || s[k] > '9') return false;
        }
        return true;
    }

    // SRT 本文を解析して "[HH:MM:SS - HH:MM:SS] 発言" の行リストにする
    public static List<string> ParseSrtToLines(string srtText) {
        List<string> lines = new List<string>();
        if (string.IsNullOrEmpty(srtText)) return lines;
        string text = srtText;
        if (text.Length > 0 && text[0] == '\uFEFF') text = text.Substring(1);
        text = text.Replace("\r\n", "\n").Replace("\r", "\n");
        string[] src = text.Split('\n');
        System.Text.RegularExpressions.Regex timeRe = new System.Text.RegularExpressions.Regex(@"(\d{1,3}):(\d{1,2}):(\d{1,2})(?:[,.]\d{1,3})?\s*-->\s*(\d{1,3}):(\d{1,2}):(\d{1,2})(?:[,.]\d{1,3})?");
        int i = 0;
        while (i < src.Length) {
            System.Text.RegularExpressions.Match m = timeRe.Match(src[i]);
            if (!m.Success) { i++; continue; }
            string start = FormatHms(m.Groups[1].Value, m.Groups[2].Value, m.Groups[3].Value);
            string end = FormatHms(m.Groups[4].Value, m.Groups[5].Value, m.Groups[6].Value);
            i++;
            List<string> parts = new List<string>();
            while (i < src.Length && src[i].Trim().Length > 0) {
                // 次のブロックの番号行（数字だけで、その次が時刻行）なら本文ではない
                if (IsAllDigits(src[i].Trim()) && i + 1 < src.Length && timeRe.IsMatch(src[i + 1])) break;
                string t = System.Text.RegularExpressions.Regex.Replace(src[i], @"<[^>]+>", "").Trim();
                t = t.Trim('\uFEFF');
                if (t.Length > 0) parts.Add(t);
                i++;
            }
            if (parts.Count == 0) continue;
            lines.Add("[" + start + " - " + end + "] " + string.Join(" ", parts.ToArray()));
        }
        return lines;
    }

    public static int CountSrtSegments(string srtText) {
        return ParseSrtToLines(srtText).Count;
    }

    // NotebookLM 向けの文字起こし本文（見出し＋メタ情報＋発言行）
    public static string ParseSrtToTimestampedTranscript(string srtText, string videoFileName, string durationText, string processedAt, string modelName, string language) {
        List<string> lines = ParseSrtToLines(srtText);
        StringBuilder sb = new StringBuilder();
        sb.Append("# 文字起こし: " + (videoFileName == null ? "" : videoFileName) + "\r\n");
        if (!string.IsNullOrEmpty(durationText)) sb.Append("動画の長さ: " + durationText + "\r\n");
        if (!string.IsNullOrEmpty(processedAt)) sb.Append("処理日時: " + processedAt + "\r\n");
        if (!string.IsNullOrEmpty(modelName)) sb.Append("モデル: " + modelName + "\r\n");
        if (!string.IsNullOrEmpty(language)) sb.Append("言語: " + language + "\r\n");
        sb.Append("発言数: " + lines.Count.ToString(CultureInfo.InvariantCulture) + "\r\n");
        sb.Append("時刻の形式: [開始 - 終了]（時:分:秒。フレームPDFのしおりと同じ形式）\r\n");
        sb.Append("\r\n");
        foreach (string l in lines) sb.Append(l + "\r\n");
        if (lines.Count == 0) sb.Append("（発言は検出されませんでした）\r\n");
        return sb.ToString();
    }

    public static string ParseSrtToTranscript(string srtText, string videoFileName) {
        return ParseSrtToTimestampedTranscript(srtText, videoFileName, "", "", "", "");
    }

    // 1本の動画をローカル whisper.cpp で文字起こしする
    public static Mp4TranscribeResult RunWhisperTranscribe(string ffmpegPath, string whisperCli, string modelPath, string videoPath, string outputDir, string baseName, string language, int threads, bool saveSrt) {
        Mp4TranscribeResult res = new Mp4TranscribeResult();
        string tempWav = Path.Combine(outputDir, baseName + "_whisper_tmp_16k.wav");
        string outPrefix = Path.Combine(outputDir, baseName + "_transcript");
        string srtPath = outPrefix + ".srt";
        string txtPath = outPrefix + ".txt";
        try {
            if (cancelRequested) { res.Cancelled = true; res.Message = "キャンセルされました。"; return res; }
            if (string.IsNullOrEmpty(whisperCli) || !File.Exists(whisperCli)) { res.Message = "whisper-cli が見つかりません: " + whisperCli; return res; }
            if (string.IsNullOrEmpty(modelPath) || !File.Exists(modelPath)) { res.Message = "whisper のモデル(.bin)が見つかりません: " + modelPath; return res; }
            if (!Directory.Exists(outputDir)) Directory.CreateDirectory(outputDir);
            TryDelete(tempWav);
            Mp4AudioResult wav = MakeWhisperWav(ffmpegPath, videoPath, tempWav);
            if (wav.Cancelled) { res.Cancelled = true; res.Message = "キャンセルされました。"; return res; }
            if (wav.NoAudio) { res.NoAudio = true; res.Message = "音声ストリームがないため文字起こしをスキップしました。"; return res; }
            if (!wav.Ok) { res.Message = "文字起こし用の音声準備に失敗しました: " + wav.Message; return res; }

            string lang = string.IsNullOrEmpty(language) ? "ja" : language.Trim();
            StringBuilder args = new StringBuilder();
            args.Append("-m " + Quote(modelPath) + " -f " + Quote(tempWav) + " -l " + Quote(lang));
            if (threads > 0) args.Append(" -t " + threads.ToString(CultureInfo.InvariantCulture));
            args.Append(" -osrt -of " + Quote(outPrefix));
            TryDelete(srtPath);
            ProcResult r = RunProcess(whisperCli, args.ToString());
            if (r.Cancelled) { res.Cancelled = true; res.Message = "キャンセルされました。"; return res; }
            if (r.StartError.Length > 0) { res.Message = "whisper-cli を起動できませんでした: " + r.StartError; return res; }
            if (!File.Exists(srtPath)) {
                res.Message = "whisper-cli が SRT を出力しませんでした (終了コード " + r.ExitCode.ToString(CultureInfo.InvariantCulture) + "): " + Tail(r.StdErr + "\n" + r.StdOut, 400);
                return res;
            }
            string srtText = File.ReadAllText(srtPath, new UTF8Encoding(false));
            string duration = GetDurationText(ffmpegPath, videoPath);
            string stamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
            string body = ParseSrtToTimestampedTranscript(srtText, Path.GetFileName(videoPath), duration, stamp, Path.GetFileName(modelPath), lang);
            File.WriteAllText(txtPath, body, new UTF8Encoding(true));
            res.SegmentCount = CountSrtSegments(srtText);
            res.TranscriptPath = txtPath;
            if (saveSrt) {
                res.SrtPath = srtPath;
            } else {
                TryDelete(srtPath);
            }
            res.Ok = true;
            res.Message = "OK";
            if (r.ExitCode != 0) res.Message = "OK (whisper-cli 終了コード " + r.ExitCode.ToString(CultureInfo.InvariantCulture) + ")";
            return res;
        } catch (Exception ex) {
            res.Message = "文字起こしでエラー: " + ex.Message;
            return res;
        } finally {
            TryDelete(tempWav);
        }
    }
}

// ===================== PDF 1.4 しおり付き multi-up 出力 (NotebookLM 向け) =====================
public class Mp4PdfOptions {
    public string OutputMode = FastPdfBookmarkWriter.OutPdfOnly;
    public string PaperSize = "A2";
    public string Orientation = "横";
    public int Cols = 3;
    public int Rows = 3;
    public int MaxPages = 50;
    public double MaxSizeMB = 150;
    public int MaxWidthPx = 0;
    public int JpegQuality = 80;

    public Mp4PdfOptions() { }

    public Mp4PdfOptions Clone() {
        Mp4PdfOptions o = new Mp4PdfOptions();
        o.OutputMode = OutputMode;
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

public class PdfFrameItem {
    public byte[] Jpeg;
    public int Width;
    public int Height;
    public double TimeSec;
    public int Seq;
    public string Label;

    public PdfFrameItem() { }

    public PdfFrameItem(byte[] jpeg, int width, int height, double timeSec, int seq, string label) {
        Jpeg = jpeg;
        Width = width;
        Height = height;
        TimeSec = timeSec;
        Seq = seq;
        Label = label;
    }
}

public class FastPdfBookmarkWriter {
    public const string OutPdfOnly = "PDFのみ出力（画像ファイルを増やさない・おすすめ）";
    public const string OutPdfAndImages = "PDF＋個別画像の両方を出力";
    public const string OutImagesOnly = "個別画像のみ出力（従来どおり）";

    private static readonly Encoding Latin1 = Encoding.GetEncoding(28591);

    public static bool WantsPdf(string outputMode) {
        if (outputMode == null) return false;
        string m = outputMode.Trim();
        return m == OutPdfOnly || m == OutPdfAndImages || m.StartsWith("PDFのみ", StringComparison.Ordinal) || m.StartsWith("PDF＋", StringComparison.Ordinal) || m.StartsWith("PDF+", StringComparison.Ordinal);
    }

    public static bool WantsImages(string outputMode) {
        if (outputMode == null) return true;
        string m = outputMode.Trim();
        if (m == OutPdfOnly || m.StartsWith("PDFのみ", StringComparison.Ordinal)) return false;
        return true;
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

    public static string FrameCaption(PdfFrameItem f) {
        string s = FormatTime(f.TimeSec) + " (" + SeqText(f.Seq) + ")";
        if (!string.IsNullOrEmpty(f.Label)) s += " " + ToAscii(f.Label);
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
        public PdfFrameItem Frame;
        public double X;
        public double Top;
    }

    private class PdfPage {
        public int Index;
        public List<PlacedFrame> Frames = new List<PlacedFrame>();
        public string Content;
        public string HeaderText;
    }

    private static List<PdfPage> LayoutPages(List<PdfFrameItem> frames, double pageW, double pageH, int cols, int rows, string docTitle) {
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
                PdfFrameItem f = frames[k];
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
            string first = FormatTime(frames[start].TimeSec);
            string last = FormatTime(frames[end - 1].TimeSec);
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
    private static byte[] BuildPdf(List<PdfPage> pages, List<PdfFrameItem> allFrames, double pageW, double pageH, string docTitle) {
        // オブジェクト番号の割り当て
        // 1: Catalog, 2: Pages, 3: Outlines, 4: Font
        int next = 5;
        int[] pageObj = new int[pages.Count];
        int[] contentObj = new int[pages.Count];
        Dictionary<PdfFrameItem, int> imageObj = new Dictionary<PdfFrameItem, int>();
        List<PdfFrameItem> images = new List<PdfFrameItem>();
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
        foreach (PdfFrameItem f in images) {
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
            string first = pg.Frames.Count > 0 ? FormatTime(pg.Frames[0].Frame.TimeSec) : "00:00:00";
            string last = pg.Frames.Count > 0 ? FormatTime(pg.Frames[pg.Frames.Count - 1].Frame.TimeSec) : "00:00:00";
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
                cd.Append("<< /Title " + ToUtf16Hex(FrameCaption(pf.Frame)) + " /Parent " + parentObj[i].ToString(CultureInfo.InvariantCulture) + " 0 R");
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

    private static string ImageName(PdfFrameItem f, List<PdfFrameItem> all) {
        int idx = all.IndexOf(f);
        return "Im" + (idx + 1).ToString(CultureInfo.InvariantCulture);
    }

    // Content stream refers to /Im<k+1> by global frame index. Ensure layout uses same naming.
    // LayoutPages currently names by global index k+1 where k is index in frames list. Good if allFrames == frames.

    public static List<string> WritePdfFiles(string outputDir, string baseName, List<PdfFrameItem> frames, Mp4PdfOptions opt, string docTitle) {
        List<string> written = new List<string>();
        if (frames == null || frames.Count == 0) return written;
        if (opt == null) opt = new Mp4PdfOptions();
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
        }
        return written;
    }

    // ヘッドレス／Windows 検証用：画像ファイル群から PDF を作る
    public static string[] WritePdfFromImageFiles(string[] imagePaths, double[] times, string outputDir, string baseName, string paperSize, string orientation, int cols, int rows, int maxPages, double maxSizeMB, int jpegQuality, int maxWidthPx) {
        List<PdfFrameItem> frames = new List<PdfFrameItem>();
        for (int i = 0; i < imagePaths.Length; i++) {
            using (Bitmap bmp = new Bitmap(imagePaths[i])) {
                double t = (times != null && i < times.Length) ? times[i] : i;
                frames.Add(MakePdfFrame(bmp, t, i + 1, null, jpegQuality, maxWidthPx));
            }
        }
        Mp4PdfOptions opt = new Mp4PdfOptions();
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
        List<PdfFrameItem> frames = new List<PdfFrameItem>();
        for (int i = 0; i < bitmaps.Length; i++) {
            double t = (times != null && i < times.Length) ? times[i] : i;
            frames.Add(MakePdfFrame(bitmaps[i], t, i + 1, null, jpegQuality, maxWidthPx));
        }
        Mp4PdfOptions opt = new Mp4PdfOptions();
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

    public static PdfFrameItem MakePdfFrame(Bitmap src, double timeSec, int seq, string label, int jpegQuality, int maxWidthPx) {
        Bitmap resized = ResizeForOutput(src, maxWidthPx);
        Bitmap use = resized != null ? resized : src;
        try {
            byte[] jpg = EncodeJpeg(use, jpegQuality);
            int w = use.Width, h = use.Height;
            int jw, jh, jc;
            if (ReadJpegInfo(jpg, out jw, out jh, out jc)) { w = jw; h = jh; }
            return new PdfFrameItem(jpg, w, h, timeSec, seq, label);
        } finally {
            if (resized != null) resized.Dispose();
        }
    }
}

public class Mp4ExtractJob {
    private Thread worker;
    public volatile bool Finished = false;
    public volatile string ErrorMessage = "";
    public Mp4ExtractSummary Result = null;

    public void Start(string inputPath, string outputDir, double intervalValue, string intervalUnit, double threshold, string compareMode, string extractMode, string imageFormat, int jpegQuality, string ffmpegPath, bool includeSubfolders, string scriptDir) {
        Mp4PdfOptions legacy = new Mp4PdfOptions();
        legacy.OutputMode = FastPdfBookmarkWriter.OutImagesOnly;
        Start(inputPath, outputDir, intervalValue, intervalUnit, threshold, compareMode, extractMode, imageFormat, jpegQuality, ffmpegPath, includeSubfolders, scriptDir, legacy);
    }

    public void Start(string inputPath, string outputDir, double intervalValue, string intervalUnit, double threshold, string compareMode, string extractMode, string imageFormat, int jpegQuality, string ffmpegPath, bool includeSubfolders, string scriptDir, Mp4PdfOptions pdfOptions) {
        Finished = false;
        ErrorMessage = "";
        Result = null;
        FastMp4FrameExtractor.ResetCancel();
        worker = new Thread(delegate() {
            try {
                Result = FastMp4FrameExtractor.ExtractDetailed(inputPath, outputDir, intervalValue, intervalUnit, threshold, compareMode, extractMode, imageFormat, jpegQuality, ffmpegPath, includeSubfolders, scriptDir, pdfOptions);
            } catch (Exception ex) {
                ErrorMessage = ex.Message;
            } finally {
                Finished = true;
            }
        });
        worker.IsBackground = true;
        worker.Start();
    }

    public void Start(string inputPath, string outputDir, double intervalValue, string intervalUnit, double threshold, string compareMode, string extractMode, string imageFormat, int jpegQuality, string ffmpegPath, bool includeSubfolders, string scriptDir, Mp4PdfOptions pdfOptions, Mp4AudioOptions audioOptions) {
        Finished = false;
        ErrorMessage = "";
        Result = null;
        FastMp4FrameExtractor.ResetCancel();
        worker = new Thread(delegate() {
            try {
                Result = FastMp4FrameExtractor.ExtractDetailed(inputPath, outputDir, intervalValue, intervalUnit, threshold, compareMode, extractMode, imageFormat, jpegQuality, ffmpegPath, includeSubfolders, scriptDir, pdfOptions, audioOptions);
            } catch (Exception ex) {
                ErrorMessage = ex.Message;
            } finally {
                Finished = true;
            }
        });
        worker.IsBackground = true;
        worker.Start();
    }
}
"@

Add-Type -TypeDefinition $fastMp4Cs -Language CSharp -ReferencedAssemblies @("System.Drawing", "System.Windows.Forms")

$scriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$configPath = Join-Path $scriptDir "mp4_frame_extractor_settings.json"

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
        [string]$InputPath,
        [string]$OutDir,
        [bool]$IncludeSubfolders,
        [string]$Interval,
        [string]$IntervalUnit,
        [string]$Threshold,
        [string]$CompareMode,
        [string]$ExtractMode,
        [string]$ImageFormat,
        [string]$JpegQuality,
        [string]$FfmpegPath,
        [string]$PdfOutputMode,
        [string]$PdfPaperSize,
        [string]$PdfOrientation,
        [string]$PdfCols,
        [string]$PdfRows,
        [string]$PdfMaxPages,
        [string]$PdfMaxSizeMB,
        [string]$MaxWidthPx,
        [bool]$ExportAudio,
        [string]$AudioFormat,
        [bool]$Transcribe,
        [string]$WhisperCliPath,
        [string]$WhisperModelPath,
        [string]$WhisperLanguage,
        [string]$WhisperThreads,
        [bool]$SaveSrt
    )
    $obj = [PSCustomObject]@{
        InputPath         = $InputPath
        OutDir            = $OutDir
        IncludeSubfolders = $IncludeSubfolders
        Interval          = $Interval
        IntervalUnit      = $IntervalUnit
        Threshold         = $Threshold
        CompareMode       = $CompareMode
        ExtractMode       = $ExtractMode
        ImageFormat       = $ImageFormat
        JpegQuality       = $JpegQuality
        FfmpegPath        = $FfmpegPath
        PdfOutputMode     = $PdfOutputMode
        PdfPaperSize      = $PdfPaperSize
        PdfOrientation    = $PdfOrientation
        PdfCols           = $PdfCols
        PdfRows           = $PdfRows
        PdfMaxPages       = $PdfMaxPages
        PdfMaxSizeMB      = $PdfMaxSizeMB
        MaxWidthPx        = $MaxWidthPx
        ExportAudio       = $ExportAudio
        AudioFormat       = $AudioFormat
        Transcribe        = $Transcribe
        WhisperCliPath    = $WhisperCliPath
        WhisperModelPath  = $WhisperModelPath
        WhisperLanguage   = $WhisperLanguage
        WhisperThreads    = $WhisperThreads
        SaveSrt           = $SaveSrt
    }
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

function ConvertTo-DoubleSafe {
    param([string]$Text, [ref]$Value)
    $t = $Text.Trim()
    $styles = [System.Globalization.NumberStyles]::Float
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $cur = [System.Globalization.CultureInfo]::CurrentCulture
    $v = 0.0
    if ([double]::TryParse($t, $styles, $inv, [ref]$v) -or [double]::TryParse($t, $styles, $cur, [ref]$v)) {
        $Value.Value = $v
        return $true
    }
    return $false
}

# --- 入手先ヘルプ（クリックできるリンク付きダイアログ） ---
function New-Mp4HelpDialog {
    param(
        [ValidateSet("whisper", "ffmpeg")]
        [string]$Kind = "whisper"
    )
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Font = New-Object System.Drawing.Font("Yu Gothic UI", 9)
    $dlg.FormBorderStyle = "FixedDialog"
    $dlg.MaximizeBox = $false
    $dlg.MinimizeBox = $false
    $dlg.ShowInTaskbar = $false
    $dlg.StartPosition = "CenterParent"
    $dlg.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::None

    $intro = New-Object System.Windows.Forms.Label
    $intro.Location = New-Object System.Drawing.Point(16, 14)
    $intro.Size = New-Object System.Drawing.Size(608, 40)
    $dlg.Controls.Add($intro)

    if ($Kind -eq "ffmpeg") {
        $dlg.Text = "ffmpeg.exe の入手先"
        $intro.Text = "動画の読み込みには ffmpeg.exe が必要です。次のリンクから入手できます（リンクをクリックするとブラウザーで開きます）。"
        $links = @(
            @{ Text = "ffmpeg Windows ビルド（gyan.dev）"; Url = "https://www.gyan.dev/ffmpeg/builds/" }
        )
        $noteText = "winget を使う場合は、PowerShell かコマンドプロンプトで次を実行します。" + [Environment]::NewLine + "    winget install Gyan.FFmpeg" + [Environment]::NewLine + [Environment]::NewLine + "ffmpeg.exe は、このスクリプトと同じフォルダ（またはその中の ffmpeg / bin フォルダ）に置くと自動で見つかります。「ffmpeg.exe」欄の「選択...」で場所を指定することもできます。"
        $noteHeight = 110
    } else {
        $dlg.Text = "whisper.cpp とモデルの入手先"
        $intro.Text = "ローカル文字起こしには、whisper.cpp 本体（whisper-cli.exe）と音声モデル（.bin）が 1 つ必要です。次のリンクから入手できます（リンクをクリックするとブラウザーで開きます）。"
        $links = @(
            @{ Text = "whisper.cpp 本体（Windows x64 ZIP）"; Url = "https://github.com/ggml-org/whisper.cpp/releases/download/b5907/whisper-bin-x64.zip" },
            @{ Text = "whisper.cpp リリースページ"; Url = "https://github.com/ggml-org/whisper.cpp/releases/tag/b5907" },
            @{ Text = "日本語音声モデル一覧（Hugging Face）"; Url = "https://huggingface.co/ggerganov/whisper.cpp/tree/main" }
        )
        $noteText = "ggml-large-v3-turbo-q5_0.bin（約574MB・精度と速度のバランス良）または ggml-small.bin（約488MB・軽量）を 1 つダウンロードし、解凍した whisper-cli.exe（同梱 .dll ごと）と同じフォルダに置くか「参照...」で指定すると完全オフラインで文字起こしできます。"
        $noteHeight = 76
    }

    $y = 60
    $urlLines = New-Object System.Collections.Generic.List[string]
    foreach ($item in $links) {
        $cap = New-Object System.Windows.Forms.Label
        $cap.Text = [string]$item.Text
        $cap.Location = New-Object System.Drawing.Point(16, $y)
        $cap.Size = New-Object System.Drawing.Size(608, 20)
        $dlg.Controls.Add($cap)

        $lnk = New-Object System.Windows.Forms.LinkLabel
        $lnk.Text = [string]$item.Url
        $lnk.Tag = [string]$item.Url
        $lnk.Location = New-Object System.Drawing.Point(32, ($y + 21))
        $lnk.Size = New-Object System.Drawing.Size(592, 20)
        $lnk.AutoEllipsis = $true
        $lnk.LinkArea = New-Object System.Windows.Forms.LinkArea(0, ([string]$item.Url).Length)
        $lnk.Add_LinkClicked({
            param($sender, $e)
            $url = [string]$sender.Tag
            if ([string]::IsNullOrWhiteSpace($url)) { return }
            try {
                Start-Process $url
            } catch {
                [System.Windows.Forms.MessageBox]::Show("リンクを開けませんでした。" + [Environment]::NewLine + $url + [Environment]::NewLine + $_.Exception.Message, "リンク") | Out-Null
            }
        })
        $dlg.Controls.Add($lnk)
        $urlLines.Add(([string]$item.Text + ": " + [string]$item.Url))
        $y += 48
    }

    $note = New-Object System.Windows.Forms.Label
    $note.Text = $noteText
    $note.Location = New-Object System.Drawing.Point(16, ($y + 4))
    $note.Size = New-Object System.Drawing.Size(608, $noteHeight)
    $dlg.Controls.Add($note)

    $btnY = $y + 4 + $noteHeight + 12
    $btnCopy = New-Object System.Windows.Forms.Button
    $btnCopy.Text = "URLをコピー"
    $btnCopy.Location = New-Object System.Drawing.Point(392, $btnY)
    $btnCopy.Size = New-Object System.Drawing.Size(112, 30)
    $btnCopy.Tag = ($urlLines -join [Environment]::NewLine)
    $btnCopy.Add_Click({
        param($sender, $e)
        try {
            [System.Windows.Forms.Clipboard]::SetText([string]$sender.Tag)
        } catch {
            [System.Windows.Forms.MessageBox]::Show("コピーできませんでした。" + [Environment]::NewLine + $_.Exception.Message, "URLをコピー") | Out-Null
        }
    })
    $dlg.Controls.Add($btnCopy)

    $btnClose = New-Object System.Windows.Forms.Button
    $btnClose.Text = "閉じる"
    $btnClose.Location = New-Object System.Drawing.Point(512, $btnY)
    $btnClose.Size = New-Object System.Drawing.Size(112, 30)
    $btnClose.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $dlg.Controls.Add($btnClose)
    $dlg.AcceptButton = $btnClose
    $dlg.CancelButton = $btnClose

    $dlg.ClientSize = New-Object System.Drawing.Size(640, ($btnY + 30 + 14))
    return $dlg
}

function Show-Mp4HelpDialog {
    param(
        [ValidateSet("whisper", "ffmpeg")]
        [string]$Kind = "whisper"
    )
    $dlg = $null
    try {
        $dlg = New-Mp4HelpDialog -Kind $Kind
        [void]$dlg.ShowDialog()
    } catch {
        [System.Windows.Forms.MessageBox]::Show("ヘルプ画面を表示できませんでした。" + [Environment]::NewLine + $_.Exception.Message, "ヘルプ") | Out-Null
    } finally {
        if ($null -ne $dlg) { $dlg.Dispose() }
    }
}

if ($NoGui) { return }

# --- 前回設定の読み込み ---
$cfg = Load-Config


# --- GUI フォーム構築 ---
$form = New-Object System.Windows.Forms.Form
$form.Text = "MP4フレーム抽出ツール (高速版)"
$form.Size = New-Object System.Drawing.Size(660, 740)
$form.AutoScroll = $true
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false

$lblSrc = New-Object System.Windows.Forms.Label
$lblSrc.Text = "入力 (動画/フォルダ):"
$lblSrc.Location = New-Object System.Drawing.Point(15, 18)
$lblSrc.Size = New-Object System.Drawing.Size(130, 20)
$form.Controls.Add($lblSrc)

$txtSrc = New-Object System.Windows.Forms.TextBox
$txtSrc.Location = New-Object System.Drawing.Point(150, 15)
$txtSrc.Size = New-Object System.Drawing.Size(310, 22)
$txtSrc.Text = [string](Get-CfgValue -Cfg $cfg -Name "InputPath" -Default "")
$form.Controls.Add($txtSrc)

$btnSrcFile = New-Object System.Windows.Forms.Button
$btnSrcFile.Text = "ファイル選択..."
$btnSrcFile.Location = New-Object System.Drawing.Point(468, 13)
$btnSrcFile.Size = New-Object System.Drawing.Size(85, 25)
$btnSrcFile.Add_Click({
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = "動画ファイルを選択してください"
    $dlg.Filter = "MP4 (*.mp4)|*.mp4|動画ファイル (*.mp4;*.mov;*.mkv;*.avi)|*.mp4;*.mov;*.mkv;*.avi|すべてのファイル (*.*)|*.*"
    $dlg.FilterIndex = 1
    $cur = $txtSrc.Text.Trim()
    if ($cur -and (Test-Path -LiteralPath $cur -PathType Leaf)) { $dlg.InitialDirectory = Split-Path -Parent $cur }
    elseif ($cur -and (Test-Path -LiteralPath $cur -PathType Container)) { $dlg.InitialDirectory = $cur }
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $txtSrc.Text = $dlg.FileName }
})
$form.Controls.Add($btnSrcFile)

$btnSrcDir = New-Object System.Windows.Forms.Button
$btnSrcDir.Text = "フォルダ選択..."
$btnSrcDir.Location = New-Object System.Drawing.Point(558, 13)
$btnSrcDir.Size = New-Object System.Drawing.Size(80, 25)
$btnSrcDir.Add_Click({
    $selected = [ModernFolderPickerMp4]::ShowDialog("動画ファイルを含むフォルダを選択してください", $txtSrc.Text.Trim())
    if ($selected) { $txtSrc.Text = $selected }
})
$form.Controls.Add($btnSrcDir)

$chkSub = New-Object System.Windows.Forms.CheckBox
$chkSub.Text = "サブフォルダも含める"
$chkSub.Location = New-Object System.Drawing.Point(150, 42)
$chkSub.Size = New-Object System.Drawing.Size(220, 22)
$chkSub.Checked = [bool](Get-CfgValue -Cfg $cfg -Name "IncludeSubfolders" -Default $false)
$form.Controls.Add($chkSub)

$lblOut = New-Object System.Windows.Forms.Label
$lblOut.Text = "保存先フォルダ:"
$lblOut.Location = New-Object System.Drawing.Point(15, 73)
$lblOut.Size = New-Object System.Drawing.Size(130, 20)
$form.Controls.Add($lblOut)

$txtOut = New-Object System.Windows.Forms.TextBox
$txtOut.Location = New-Object System.Drawing.Point(150, 70)
$txtOut.Size = New-Object System.Drawing.Size(390, 22)
$txtOut.Text = [string](Get-CfgValue -Cfg $cfg -Name "OutDir" -Default "")
$form.Controls.Add($txtOut)

$btnOut = New-Object System.Windows.Forms.Button
$btnOut.Text = "選択..."
$btnOut.Location = New-Object System.Drawing.Point(550, 68)
$btnOut.Size = New-Object System.Drawing.Size(88, 25)
$btnOut.Add_Click({
    $selected = [ModernFolderPickerMp4]::ShowDialog("保存先フォルダを選択してください", $txtOut.Text.Trim())
    if ($selected) { $txtOut.Text = $selected }
})
$form.Controls.Add($btnOut)

$lblInterval = New-Object System.Windows.Forms.Label
$lblInterval.Text = "抽出間隔:"
$lblInterval.Location = New-Object System.Drawing.Point(15, 108)
$lblInterval.Size = New-Object System.Drawing.Size(130, 20)
$form.Controls.Add($lblInterval)

$txtInterval = New-Object System.Windows.Forms.TextBox
$txtInterval.Location = New-Object System.Drawing.Point(150, 105)
$txtInterval.Size = New-Object System.Drawing.Size(80, 22)
$txtInterval.Text = [string](Get-CfgValue -Cfg $cfg -Name "Interval" -Default "1")
$form.Controls.Add($txtInterval)

$cmbUnit = New-Object System.Windows.Forms.ComboBox
$cmbUnit.DropDownStyle = "DropDownList"
$cmbUnit.Location = New-Object System.Drawing.Point(238, 105)
$cmbUnit.Size = New-Object System.Drawing.Size(60, 22)
[void]$cmbUnit.Items.Add("秒")
[void]$cmbUnit.Items.Add("分")
$unitSaved = [string](Get-CfgValue -Cfg $cfg -Name "IntervalUnit" -Default "秒")
$cmbUnit.SelectedItem = if ($cmbUnit.Items.Contains($unitSaved)) { $unitSaved } else { "秒" }
$form.Controls.Add($cmbUnit)

$lblThreshold = New-Object System.Windows.Forms.Label
$lblThreshold.Text = "類似度しきい値 (%):"
$lblThreshold.Location = New-Object System.Drawing.Point(320, 108)
$lblThreshold.Size = New-Object System.Drawing.Size(120, 20)
$form.Controls.Add($lblThreshold)

$txtThreshold = New-Object System.Windows.Forms.TextBox
$txtThreshold.Location = New-Object System.Drawing.Point(445, 105)
$txtThreshold.Size = New-Object System.Drawing.Size(80, 22)
$txtThreshold.Text = [string](Get-CfgValue -Cfg $cfg -Name "Threshold" -Default "92")
$form.Controls.Add($txtThreshold)

$lblCompare = New-Object System.Windows.Forms.Label
$lblCompare.Text = "比較方法:"
$lblCompare.Location = New-Object System.Drawing.Point(15, 143)
$lblCompare.Size = New-Object System.Drawing.Size(130, 20)
$form.Controls.Add($lblCompare)

$cmbCompare = New-Object System.Windows.Forms.ComboBox
$cmbCompare.DropDownStyle = "DropDownList"
$cmbCompare.Location = New-Object System.Drawing.Point(150, 140)
$cmbCompare.Size = New-Object System.Drawing.Size(250, 22)
[void]$cmbCompare.Items.Add("直前の保存画像と比較")
[void]$cmbCompare.Items.Add("保存済みの全画像と比較")
$cmpSaved = [string](Get-CfgValue -Cfg $cfg -Name "CompareMode" -Default "直前の保存画像と比較")
$cmbCompare.SelectedItem = if ($cmbCompare.Items.Contains($cmpSaved)) { $cmpSaved } else { "直前の保存画像と比較" }
$form.Controls.Add($cmbCompare)

$lblExtract = New-Object System.Windows.Forms.Label
$lblExtract.Text = "抽出方式:"
$lblExtract.Location = New-Object System.Drawing.Point(15, 178)
$lblExtract.Size = New-Object System.Drawing.Size(130, 20)
$form.Controls.Add($lblExtract)

$cmbExtract = New-Object System.Windows.Forms.ComboBox
$cmbExtract.DropDownStyle = "DropDownList"
$cmbExtract.Location = New-Object System.Drawing.Point(150, 175)
$cmbExtract.Size = New-Object System.Drawing.Size(250, 22)
[void]$cmbExtract.Items.Add("自動（おすすめ）")
[void]$cmbExtract.Items.Add("入力シーク優先")
[void]$cmbExtract.Items.Add("一括デコード")
$extSaved = [string](Get-CfgValue -Cfg $cfg -Name "ExtractMode" -Default "自動（おすすめ）")
$cmbExtract.SelectedItem = if ($cmbExtract.Items.Contains($extSaved)) { $extSaved } else { "自動（おすすめ）" }
$form.Controls.Add($cmbExtract)


$lblFormat = New-Object System.Windows.Forms.Label
$lblFormat.Text = "出力形式:"
$lblFormat.Location = New-Object System.Drawing.Point(15, 213)
$lblFormat.Size = New-Object System.Drawing.Size(130, 20)
$form.Controls.Add($lblFormat)

$cmbFormat = New-Object System.Windows.Forms.ComboBox
$cmbFormat.DropDownStyle = "DropDownList"
$cmbFormat.Location = New-Object System.Drawing.Point(150, 210)
$cmbFormat.Size = New-Object System.Drawing.Size(80, 22)
[void]$cmbFormat.Items.Add("jpg")
[void]$cmbFormat.Items.Add("png")
$fmtSaved = [string](Get-CfgValue -Cfg $cfg -Name "ImageFormat" -Default "jpg")
$cmbFormat.SelectedItem = if ($cmbFormat.Items.Contains($fmtSaved)) { $fmtSaved } else { "jpg" }
$form.Controls.Add($cmbFormat)

$lblQuality = New-Object System.Windows.Forms.Label
$lblQuality.Text = "JPEG品質 (1-100):"
$lblQuality.Location = New-Object System.Drawing.Point(250, 213)
$lblQuality.Size = New-Object System.Drawing.Size(110, 20)
$form.Controls.Add($lblQuality)

$txtQuality = New-Object System.Windows.Forms.TextBox
$txtQuality.Location = New-Object System.Drawing.Point(365, 210)
$txtQuality.Size = New-Object System.Drawing.Size(60, 22)
$txtQuality.Text = [string](Get-CfgValue -Cfg $cfg -Name "JpegQuality" -Default "80")
$form.Controls.Add($txtQuality)

$lblFf = New-Object System.Windows.Forms.Label
$lblFf.Text = "ffmpeg.exe:"
$lblFf.Location = New-Object System.Drawing.Point(15, 248)
$lblFf.Size = New-Object System.Drawing.Size(130, 20)
$form.Controls.Add($lblFf)

$txtFf = New-Object System.Windows.Forms.TextBox
$txtFf.Location = New-Object System.Drawing.Point(150, 245)
$txtFf.Size = New-Object System.Drawing.Size(352, 22)
$ffSaved = [string](Get-CfgValue -Cfg $cfg -Name "FfmpegPath" -Default "")
if (-not $ffSaved) {
    try { $ffSaved = [FastMp4FrameExtractor]::FindFfmpeg("", $scriptDir) } catch { $ffSaved = "" }
}
$txtFf.Text = $ffSaved
$form.Controls.Add($txtFf)

$btnFf = New-Object System.Windows.Forms.Button
$btnFf.Text = "選択..."
$btnFf.Location = New-Object System.Drawing.Point(508, 243)
$btnFf.Size = New-Object System.Drawing.Size(80, 25)
$btnFf.Add_Click({
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = "ffmpeg.exe を選択してください"
    $dlg.Filter = "ffmpeg.exe|ffmpeg.exe|実行ファイル (*.exe)|*.exe|すべてのファイル (*.*)|*.*"
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $txtFf.Text = $dlg.FileName }
})
$form.Controls.Add($btnFf)

$btnFfHelp = New-Object System.Windows.Forms.Button
$btnFfHelp.Text = "?"
$btnFfHelp.Font = New-Object System.Drawing.Font("Yu Gothic UI", 9, [System.Drawing.FontStyle]::Bold)
$btnFfHelp.Location = New-Object System.Drawing.Point(594, 243)
$btnFfHelp.Size = New-Object System.Drawing.Size(32, 25)
$btnFfHelp.Add_Click({ Show-Mp4HelpDialog -Kind "ffmpeg" })
$form.Controls.Add($btnFfHelp)

# --- PDF出力設定（NotebookLM向け・しおり付き） ---
$grpPdf = New-Object System.Windows.Forms.GroupBox
$grpPdf.Text = "PDF出力設定（NotebookLM向け・しおり付き）"
$grpPdf.Location = New-Object System.Drawing.Point(15, 278)
$grpPdf.Size = New-Object System.Drawing.Size(623, 150)
$form.Controls.Add($grpPdf)

$lblPdfMode = New-Object System.Windows.Forms.Label
$lblPdfMode.Text = "出力モード:"
$lblPdfMode.Location = New-Object System.Drawing.Point(12, 26)
$lblPdfMode.Size = New-Object System.Drawing.Size(80, 20)
$grpPdf.Controls.Add($lblPdfMode)

$cmbPdfMode = New-Object System.Windows.Forms.ComboBox
$cmbPdfMode.DropDownStyle = "DropDownList"
$cmbPdfMode.Location = New-Object System.Drawing.Point(95, 23)
$cmbPdfMode.Size = New-Object System.Drawing.Size(330, 22)
[void]$cmbPdfMode.Items.Add("PDFのみ出力（画像ファイルを増やさない・おすすめ）")
[void]$cmbPdfMode.Items.Add("PDF＋個別画像の両方を出力")
[void]$cmbPdfMode.Items.Add("個別画像のみ出力（従来どおり）")
$pdfModeSaved = [string](Get-CfgValue -Cfg $cfg -Name "PdfOutputMode" -Default "PDFのみ出力（画像ファイルを増やさない・おすすめ）")
$cmbPdfMode.SelectedItem = if ($cmbPdfMode.Items.Contains($pdfModeSaved)) { $pdfModeSaved } else { "PDFのみ出力（画像ファイルを増やさない・おすすめ）" }
$grpPdf.Controls.Add($cmbPdfMode)

$lblMaxW = New-Object System.Windows.Forms.Label
$lblMaxW.Text = "最大横幅(px):"
$lblMaxW.Location = New-Object System.Drawing.Point(435, 26)
$lblMaxW.Size = New-Object System.Drawing.Size(90, 20)
$grpPdf.Controls.Add($lblMaxW)

$txtMaxW = New-Object System.Windows.Forms.TextBox
$txtMaxW.Location = New-Object System.Drawing.Point(528, 23)
$txtMaxW.Size = New-Object System.Drawing.Size(80, 22)
$txtMaxW.Text = [string](Get-CfgValue -Cfg $cfg -Name "MaxWidthPx" -Default "0")
$grpPdf.Controls.Add($txtMaxW)

$lblPaper = New-Object System.Windows.Forms.Label
$lblPaper.Text = "用紙サイズ:"
$lblPaper.Location = New-Object System.Drawing.Point(12, 58)
$lblPaper.Size = New-Object System.Drawing.Size(80, 20)
$grpPdf.Controls.Add($lblPaper)

$cmbPaper = New-Object System.Windows.Forms.ComboBox
$cmbPaper.DropDownStyle = "DropDownList"
$cmbPaper.Location = New-Object System.Drawing.Point(95, 55)
$cmbPaper.Size = New-Object System.Drawing.Size(70, 22)
foreach ($pp in @("A4", "A3", "A2", "A1", "A0")) { [void]$cmbPaper.Items.Add($pp) }
$paperSaved = [string](Get-CfgValue -Cfg $cfg -Name "PdfPaperSize" -Default "A2")
$cmbPaper.SelectedItem = if ($cmbPaper.Items.Contains($paperSaved)) { $paperSaved } else { "A2" }
$grpPdf.Controls.Add($cmbPaper)

$lblOrient = New-Object System.Windows.Forms.Label
$lblOrient.Text = "向き:"
$lblOrient.Location = New-Object System.Drawing.Point(180, 58)
$lblOrient.Size = New-Object System.Drawing.Size(40, 20)
$grpPdf.Controls.Add($lblOrient)

$cmbOrient = New-Object System.Windows.Forms.ComboBox
$cmbOrient.DropDownStyle = "DropDownList"
$cmbOrient.Location = New-Object System.Drawing.Point(222, 55)
$cmbOrient.Size = New-Object System.Drawing.Size(110, 22)
[void]$cmbOrient.Items.Add("横 (Landscape)")
[void]$cmbOrient.Items.Add("縦 (Portrait)")
$orientSaved = [string](Get-CfgValue -Cfg $cfg -Name "PdfOrientation" -Default "横 (Landscape)")
$cmbOrient.SelectedItem = if ($cmbOrient.Items.Contains($orientSaved)) { $orientSaved } else { "横 (Landscape)" }
$grpPdf.Controls.Add($cmbOrient)

$lblCols = New-Object System.Windows.Forms.Label
$lblCols.Text = "列数 (1-10):"
$lblCols.Location = New-Object System.Drawing.Point(345, 58)
$lblCols.Size = New-Object System.Drawing.Size(75, 20)
$grpPdf.Controls.Add($lblCols)

$txtCols = New-Object System.Windows.Forms.TextBox
$txtCols.Location = New-Object System.Drawing.Point(422, 55)
$txtCols.Size = New-Object System.Drawing.Size(45, 22)
$txtCols.Text = [string](Get-CfgValue -Cfg $cfg -Name "PdfCols" -Default "3")
$grpPdf.Controls.Add($txtCols)

$lblRows = New-Object System.Windows.Forms.Label
$lblRows.Text = "行数 (1-10):"
$lblRows.Location = New-Object System.Drawing.Point(480, 58)
$lblRows.Size = New-Object System.Drawing.Size(75, 20)
$grpPdf.Controls.Add($lblRows)

$txtRows = New-Object System.Windows.Forms.TextBox
$txtRows.Location = New-Object System.Drawing.Point(558, 55)
$txtRows.Size = New-Object System.Drawing.Size(50, 22)
$txtRows.Text = [string](Get-CfgValue -Cfg $cfg -Name "PdfRows" -Default "3")
$grpPdf.Controls.Add($txtRows)

$lblMaxPages = New-Object System.Windows.Forms.Label
$lblMaxPages.Text = "1PDFあたりの最大ページ数 (0=無制限):"
$lblMaxPages.Location = New-Object System.Drawing.Point(12, 90)
$lblMaxPages.Size = New-Object System.Drawing.Size(230, 20)
$grpPdf.Controls.Add($lblMaxPages)

$txtMaxPages = New-Object System.Windows.Forms.TextBox
$txtMaxPages.Location = New-Object System.Drawing.Point(245, 87)
$txtMaxPages.Size = New-Object System.Drawing.Size(60, 22)
$txtMaxPages.Text = [string](Get-CfgValue -Cfg $cfg -Name "PdfMaxPages" -Default "50")
$grpPdf.Controls.Add($txtMaxPages)

$lblMaxMB = New-Object System.Windows.Forms.Label
$lblMaxMB.Text = "1PDFあたりの最大サイズMB (0=無制限):"
$lblMaxMB.Location = New-Object System.Drawing.Point(320, 90)
$lblMaxMB.Size = New-Object System.Drawing.Size(230, 20)
$grpPdf.Controls.Add($lblMaxMB)

$txtMaxMB = New-Object System.Windows.Forms.TextBox
$txtMaxMB.Location = New-Object System.Drawing.Point(548, 87)
$txtMaxMB.Size = New-Object System.Drawing.Size(60, 22)
$txtMaxMB.Text = [string](Get-CfgValue -Cfg $cfg -Name "PdfMaxSizeMB" -Default "150")
$grpPdf.Controls.Add($txtMaxMB)

$lblPdfNote = New-Object System.Windows.Forms.Label
$lblPdfNote.Text = "PDF内の画像は常にJPEG（上のJPEG品質）で埋め込みます。最大横幅 0 = 元の解像度のまま。"
$lblPdfNote.Location = New-Object System.Drawing.Point(12, 120)
$lblPdfNote.Size = New-Object System.Drawing.Size(600, 20)
$grpPdf.Controls.Add($lblPdfNote)

# --- 音声抽出・ローカル文字起こし（完全オフライン / whisper.cpp） ---
$grpAudio = New-Object System.Windows.Forms.GroupBox
$grpAudio.Text = "音声抽出・ローカル文字起こし（完全オフライン / whisper.cpp）"
$grpAudio.Location = New-Object System.Drawing.Point(15, 434)
$grpAudio.Size = New-Object System.Drawing.Size(623, 168)
$form.Controls.Add($grpAudio)

$chkAudio = New-Object System.Windows.Forms.CheckBox
$chkAudio.Text = "音声ファイルを書き出す"
$chkAudio.Location = New-Object System.Drawing.Point(12, 22)
$chkAudio.Size = New-Object System.Drawing.Size(190, 22)
$chkAudio.Checked = [bool](Get-CfgValue -Cfg $cfg -Name "ExportAudio" -Default $false)
$grpAudio.Controls.Add($chkAudio)

$lblAudioFmt = New-Object System.Windows.Forms.Label
$lblAudioFmt.Text = "音声形式:"
$lblAudioFmt.Location = New-Object System.Drawing.Point(215, 25)
$lblAudioFmt.Size = New-Object System.Drawing.Size(65, 20)
$grpAudio.Controls.Add($lblAudioFmt)

$cmbAudioFmt = New-Object System.Windows.Forms.ComboBox
$cmbAudioFmt.DropDownStyle = "DropDownList"
$cmbAudioFmt.Location = New-Object System.Drawing.Point(282, 22)
$cmbAudioFmt.Size = New-Object System.Drawing.Size(180, 22)
[void]$cmbAudioFmt.Items.Add("mp3 (軽量・128kbps)")
[void]$cmbAudioFmt.Items.Add("wav (16kHzモノラル)")
$audioFmtSaved = [string](Get-CfgValue -Cfg $cfg -Name "AudioFormat" -Default "mp3 (軽量・128kbps)")
$cmbAudioFmt.SelectedIndex = 0
if ($cmbAudioFmt.Items.Contains($audioFmtSaved)) { $cmbAudioFmt.SelectedItem = $audioFmtSaved }
elseif ($audioFmtSaved.ToLower().StartsWith("wav")) { $cmbAudioFmt.SelectedIndex = 1 }
$grpAudio.Controls.Add($cmbAudioFmt)

$chkTranscribe = New-Object System.Windows.Forms.CheckBox
$chkTranscribe.Text = "ローカル文字起こしを実行（whisper.cpp・クラウド通信なし）"
$chkTranscribe.Location = New-Object System.Drawing.Point(12, 48)
$chkTranscribe.Size = New-Object System.Drawing.Size(380, 22)
$chkTranscribe.Checked = [bool](Get-CfgValue -Cfg $cfg -Name "Transcribe" -Default $false)
$grpAudio.Controls.Add($chkTranscribe)

$chkSaveSrt = New-Object System.Windows.Forms.CheckBox
$chkSaveSrt.Text = "SRT字幕ファイルも保存"
$chkSaveSrt.Location = New-Object System.Drawing.Point(400, 48)
$chkSaveSrt.Size = New-Object System.Drawing.Size(200, 22)
$chkSaveSrt.Checked = [bool](Get-CfgValue -Cfg $cfg -Name "SaveSrt" -Default $true)
$grpAudio.Controls.Add($chkSaveSrt)

$lblWhisper = New-Object System.Windows.Forms.Label
$lblWhisper.Text = "whisper-cli.exe:"
$lblWhisper.Location = New-Object System.Drawing.Point(12, 78)
$lblWhisper.Size = New-Object System.Drawing.Size(105, 20)
$grpAudio.Controls.Add($lblWhisper)

$txtWhisper = New-Object System.Windows.Forms.TextBox
$txtWhisper.Location = New-Object System.Drawing.Point(120, 75)
$txtWhisper.Size = New-Object System.Drawing.Size(362, 22)
$whisperSaved = [string](Get-CfgValue -Cfg $cfg -Name "WhisperCliPath" -Default "")
if (-not $whisperSaved) { $whisperSaved = [Mp4AudioTools]::FindWhisperCli("", $scriptDir) }
$txtWhisper.Text = $whisperSaved
$grpAudio.Controls.Add($txtWhisper)

$btnWhisper = New-Object System.Windows.Forms.Button
$btnWhisper.Text = "参照..."
$btnWhisper.Location = New-Object System.Drawing.Point(488, 73)
$btnWhisper.Size = New-Object System.Drawing.Size(80, 25)
$btnWhisper.Add_Click({
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = "whisper-cli.exe を選択してください"
    $dlg.Filter = "whisper-cli.exe|whisper-cli.exe;main.exe|実行ファイル (*.exe)|*.exe|すべてのファイル (*.*)|*.*"
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $txtWhisper.Text = $dlg.FileName }
})
$grpAudio.Controls.Add($btnWhisper)

$btnWhisperHelp = New-Object System.Windows.Forms.Button
$btnWhisperHelp.Text = "?"
$btnWhisperHelp.Font = New-Object System.Drawing.Font("Yu Gothic UI", 9, [System.Drawing.FontStyle]::Bold)
$btnWhisperHelp.Location = New-Object System.Drawing.Point(574, 73)
$btnWhisperHelp.Size = New-Object System.Drawing.Size(32, 25)
$btnWhisperHelp.Add_Click({ Show-Mp4HelpDialog -Kind "whisper" })
$grpAudio.Controls.Add($btnWhisperHelp)

$lblModel = New-Object System.Windows.Forms.Label
$lblModel.Text = "モデル(.bin):"
$lblModel.Location = New-Object System.Drawing.Point(12, 105)
$lblModel.Size = New-Object System.Drawing.Size(105, 20)
$grpAudio.Controls.Add($lblModel)

$txtModel = New-Object System.Windows.Forms.TextBox
$txtModel.Location = New-Object System.Drawing.Point(120, 102)
$txtModel.Size = New-Object System.Drawing.Size(362, 22)
$modelSaved = [string](Get-CfgValue -Cfg $cfg -Name "WhisperModelPath" -Default "")
if (-not $modelSaved) { $modelSaved = [Mp4AudioTools]::FindWhisperModel("", $scriptDir) }
$txtModel.Text = $modelSaved
$grpAudio.Controls.Add($txtModel)

$btnModel = New-Object System.Windows.Forms.Button
$btnModel.Text = "参照..."
$btnModel.Location = New-Object System.Drawing.Point(488, 100)
$btnModel.Size = New-Object System.Drawing.Size(80, 25)
$btnModel.Add_Click({
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = "whisper のモデルファイル (.bin) を選択してください"
    $dlg.Filter = "whisper モデル (*.bin)|*.bin|すべてのファイル (*.*)|*.*"
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $txtModel.Text = $dlg.FileName }
})
$grpAudio.Controls.Add($btnModel)

$btnModelHelp = New-Object System.Windows.Forms.Button
$btnModelHelp.Text = "?"
$btnModelHelp.Font = New-Object System.Drawing.Font("Yu Gothic UI", 9, [System.Drawing.FontStyle]::Bold)
$btnModelHelp.Location = New-Object System.Drawing.Point(574, 100)
$btnModelHelp.Size = New-Object System.Drawing.Size(32, 25)
$btnModelHelp.Add_Click({ Show-Mp4HelpDialog -Kind "whisper" })
$grpAudio.Controls.Add($btnModelHelp)

$lblLang = New-Object System.Windows.Forms.Label
$lblLang.Text = "言語:"
$lblLang.Location = New-Object System.Drawing.Point(12, 134)
$lblLang.Size = New-Object System.Drawing.Size(40, 20)
$grpAudio.Controls.Add($lblLang)

$cmbLang = New-Object System.Windows.Forms.ComboBox
$cmbLang.DropDownStyle = "DropDownList"
$cmbLang.Location = New-Object System.Drawing.Point(55, 131)
$cmbLang.Size = New-Object System.Drawing.Size(70, 22)
[void]$cmbLang.Items.Add("ja")
[void]$cmbLang.Items.Add("auto")
[void]$cmbLang.Items.Add("en")
$langSaved = [string](Get-CfgValue -Cfg $cfg -Name "WhisperLanguage" -Default "ja")
$cmbLang.SelectedIndex = 0
if ($cmbLang.Items.Contains($langSaved)) { $cmbLang.SelectedItem = $langSaved }
$grpAudio.Controls.Add($cmbLang)

$lblThreads = New-Object System.Windows.Forms.Label
$lblThreads.Text = "スレッド数 (0=自動):"
$lblThreads.Location = New-Object System.Drawing.Point(140, 134)
$lblThreads.Size = New-Object System.Drawing.Size(125, 20)
$grpAudio.Controls.Add($lblThreads)

$txtThreads = New-Object System.Windows.Forms.TextBox
$txtThreads.Location = New-Object System.Drawing.Point(268, 131)
$txtThreads.Size = New-Object System.Drawing.Size(45, 22)
$txtThreads.Text = [string](Get-CfgValue -Cfg $cfg -Name "WhisperThreads" -Default "0")
$grpAudio.Controls.Add($txtThreads)

$lblAudioNote = New-Object System.Windows.Forms.Label
$lblAudioNote.Text = "whisper.cpp は同じフォルダか models に置くと自動検出します。"
$lblAudioNote.Location = New-Object System.Drawing.Point(322, 134)
$lblAudioNote.Size = New-Object System.Drawing.Size(295, 20)
$grpAudio.Controls.Add($lblAudioNote)


$progressBar = New-Object System.Windows.Forms.ProgressBar
$progressBar.Location = New-Object System.Drawing.Point(15, 610)
$progressBar.Size = New-Object System.Drawing.Size(623, 20)
$progressBar.Minimum = 0
$progressBar.Maximum = 100
$form.Controls.Add($progressBar)

$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Text = "待機中"
if ($script:ConfigLoadWarning) { $lblStatus.Text = $script:ConfigLoadWarning }
elseif (-not $txtFf.Text) { $lblStatus.Text = "ffmpeg.exe が見つかりません。場所を指定してください。" }
$lblStatus.Location = New-Object System.Drawing.Point(15, 636)
$lblStatus.Size = New-Object System.Drawing.Size(623, 36)
$form.Controls.Add($lblStatus)

$btnRun = New-Object System.Windows.Forms.Button
$btnRun.Text = "フレーム抽出を実行"
$btnRun.Location = New-Object System.Drawing.Point(150, 680)
$btnRun.Size = New-Object System.Drawing.Size(180, 36)
$form.Controls.Add($btnRun)

$btnCancel = New-Object System.Windows.Forms.Button
$btnCancel.Text = "キャンセル"
$btnCancel.Location = New-Object System.Drawing.Point(350, 680)
$btnCancel.Size = New-Object System.Drawing.Size(140, 36)
$btnCancel.Enabled = $false
$form.Controls.Add($btnCancel)


$script:Job = $null
$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 200
$timer.Add_Tick({
    $pct = [FastMp4FrameExtractor]::ProgressPercent
    if ($pct -lt 0) { $pct = 0 }
    if ($pct -gt 100) { $pct = 100 }
    $progressBar.Value = $pct
    $lblStatus.Text = [FastMp4FrameExtractor]::ProgressText
    if ($null -ne $script:Job -and $script:Job.Finished) {
        $timer.Stop()
        $btnRun.Enabled = $true
        $btnCancel.Enabled = $false
        if ($script:Job.ErrorMessage) {
            $lblStatus.Text = "エラー発生"
            $progressBar.Value = 0
            [System.Windows.Forms.MessageBox]::Show("処理中にエラーが発生しました:" + [Environment]::NewLine + $script:Job.ErrorMessage, "エラー") | Out-Null
        } elseif ($null -ne $script:Job.Result) {
            $res = $script:Job.Result
            if ($res.VideoCount -eq 0 -and -not $res.Cancelled -and $res.ErrorCount -eq 0) {
                $lblStatus.Text = $res.Message
                [System.Windows.Forms.MessageBox]::Show($res.Message, "情報") | Out-Null
            } else {
                $title = if ($res.Cancelled) { "キャンセル" } else { "完了" }
                [System.Windows.Forms.MessageBox]::Show($res.Message, $title) | Out-Null
            }
        }
        $script:Job = $null
    }
})

$btnCancel.Add_Click({
    $btnCancel.Enabled = $false
    $lblStatus.Text = "キャンセルしています..."
    [FastMp4FrameExtractor]::RequestCancel()
})

$btnRun.Add_Click({
    $nl = [Environment]::NewLine
    $src = $txtSrc.Text.Trim().Trim('"')
    $out = $txtOut.Text.Trim().Trim('"')
    if (-not $src -or -not (Test-Path -LiteralPath $src)) {
        [System.Windows.Forms.MessageBox]::Show("有効な動画ファイルまたはフォルダを選択してください。", "エラー") | Out-Null
        return
    }
    if (-not $out) {
        [System.Windows.Forms.MessageBox]::Show("保存先フォルダを選択してください。", "エラー") | Out-Null
        return
    }
    if (Test-Path -LiteralPath $out -PathType Leaf) {
        [System.Windows.Forms.MessageBox]::Show("保存先に同じ名前のファイルがあります。フォルダを指定してください:" + $nl + $out, "エラー") | Out-Null
        return
    }

    $intervalText = $txtInterval.Text.Trim()
    $intervalVal = 0.0
    if (-not (ConvertTo-DoubleSafe -Text $intervalText -Value ([ref]$intervalVal)) -or $intervalVal -le 0) {
        [System.Windows.Forms.MessageBox]::Show("抽出間隔は 0 より大きい数値で入力してください（小数も可）。" + $nl + "入力値: $intervalText", "エラー") | Out-Null
        return
    }
    $thresholdText = $txtThreshold.Text.Trim()
    $thresholdVal = 0.0
    if (-not (ConvertTo-DoubleSafe -Text $thresholdText -Value ([ref]$thresholdVal)) -or $thresholdVal -lt 0 -or $thresholdVal -gt 100) {
        [System.Windows.Forms.MessageBox]::Show("類似度しきい値は 0～100 の数値で入力してください。" + $nl + "入力値: $thresholdText", "エラー") | Out-Null
        return
    }
    $qualityText = $txtQuality.Text.Trim()
    $qualityVal = 0
    if (-not [int]::TryParse($qualityText, [ref]$qualityVal) -or $qualityVal -lt 1 -or $qualityVal -gt 100) {
        [System.Windows.Forms.MessageBox]::Show("JPEG品質は 1～100 の整数で入力してください。" + $nl + "入力値: $qualityText", "エラー") | Out-Null
        return
    }

    $colsText = $txtCols.Text.Trim()
    $colsVal = 0
    if (-not [int]::TryParse($colsText, [ref]$colsVal) -or $colsVal -lt 1 -or $colsVal -gt 10) {
        [System.Windows.Forms.MessageBox]::Show("PDF の列数は 1～10 の整数で入力してください。" + $nl + "入力値: $colsText", "エラー") | Out-Null
        return
    }
    $rowsText = $txtRows.Text.Trim()
    $rowsVal = 0
    if (-not [int]::TryParse($rowsText, [ref]$rowsVal) -or $rowsVal -lt 1 -or $rowsVal -gt 10) {
        [System.Windows.Forms.MessageBox]::Show("PDF の行数は 1～10 の整数で入力してください。" + $nl + "入力値: $rowsText", "エラー") | Out-Null
        return
    }
    $maxPagesText = $txtMaxPages.Text.Trim()
    $maxPagesVal = 0
    if (-not [int]::TryParse($maxPagesText, [ref]$maxPagesVal) -or $maxPagesVal -lt 0) {
        [System.Windows.Forms.MessageBox]::Show("1PDFあたりの最大ページ数は 0 以上の整数で入力してください（0 = 無制限）。" + $nl + "入力値: $maxPagesText", "エラー") | Out-Null
        return
    }
    $maxMBText = $txtMaxMB.Text.Trim()
    $maxMBVal = 0.0
    if (-not (ConvertTo-DoubleSafe -Text $maxMBText -Value ([ref]$maxMBVal)) -or $maxMBVal -lt 0) {
        [System.Windows.Forms.MessageBox]::Show("1PDFあたりの最大サイズ(MB)は 0 以上の数値で入力してください（0 = 無制限）。" + $nl + "入力値: $maxMBText", "エラー") | Out-Null
        return
    }
    $maxWText = $txtMaxW.Text.Trim()
    $maxWVal = 0
    if (-not [int]::TryParse($maxWText, [ref]$maxWVal) -or $maxWVal -lt 0) {
        [System.Windows.Forms.MessageBox]::Show("最大横幅(px)は 0 以上の整数で入力してください（0 = 元の解像度のまま）。" + $nl + "入力値: $maxWText", "エラー") | Out-Null
        return
    }

    $threadsText = $txtThreads.Text.Trim()
    $threadsVal = 0
    if (-not [int]::TryParse($threadsText, [ref]$threadsVal) -or $threadsVal -lt 0) {
        [System.Windows.Forms.MessageBox]::Show("スレッド数は 0 以上の整数で入力してください（0 = 自動）。" + $nl + "入力値: $threadsText", "エラー") | Out-Null
        return
    }
    $whisperText = $txtWhisper.Text.Trim().Trim('"')
    $modelText = $txtModel.Text.Trim().Trim('"')
    if ($chkTranscribe.Checked) {
        $whisperFound = [Mp4AudioTools]::FindWhisperCli($whisperText, $scriptDir)
        if (-not $whisperFound) {
            [System.Windows.Forms.MessageBox]::Show("whisper-cli.exe が見つかりません。" + $nl + "whisper.cpp の whisper-cli.exe を、このスクリプトと同じフォルダに置くか、「whisper-cli.exe」欄で場所を指定してください。" + $nl + "（ローカル文字起こしはクラウド通信を一切行いません）", "エラー") | Out-Null
            return
        }
        $modelFound = [Mp4AudioTools]::FindWhisperModel($modelText, $scriptDir)
        if (-not $modelFound) {
            [System.Windows.Forms.MessageBox]::Show("whisper のモデルファイル (.bin) が見つかりません。" + $nl + "ggml-*.bin をこのスクリプトと同じフォルダか models フォルダに置くか、「モデル(.bin)」欄で場所を指定してください。", "エラー") | Out-Null
            return
        }
    }

    $ffText = $txtFf.Text.Trim().Trim('"')
    $ffFound = [FastMp4FrameExtractor]::FindFfmpeg($ffText, $scriptDir)
    if (-not $ffFound) {
        [System.Windows.Forms.MessageBox]::Show("ffmpeg.exe が見つかりません。" + $nl + "ffmpeg をインストールして PATH を通すか、このスクリプトと同じフォルダに ffmpeg.exe を置くか、「ffmpeg.exe」欄で場所を指定してください。", "エラー") | Out-Null
        return
    }

    try {
        Save-Config -InputPath $src -OutDir $out -IncludeSubfolders $chkSub.Checked -Interval $intervalText -IntervalUnit ([string]$cmbUnit.SelectedItem) -Threshold $thresholdText -CompareMode ([string]$cmbCompare.SelectedItem) -ExtractMode ([string]$cmbExtract.SelectedItem) -ImageFormat ([string]$cmbFormat.SelectedItem) -JpegQuality $qualityText -FfmpegPath $ffText -PdfOutputMode ([string]$cmbPdfMode.SelectedItem) -PdfPaperSize ([string]$cmbPaper.SelectedItem) -PdfOrientation ([string]$cmbOrient.SelectedItem) -PdfCols $colsText -PdfRows $rowsText -PdfMaxPages $maxPagesText -PdfMaxSizeMB $maxMBText -MaxWidthPx $maxWText -ExportAudio $chkAudio.Checked -AudioFormat ([string]$cmbAudioFmt.SelectedItem) -Transcribe $chkTranscribe.Checked -WhisperCliPath $whisperText -WhisperModelPath $modelText -WhisperLanguage ([string]$cmbLang.SelectedItem) -WhisperThreads $threadsText -SaveSrt $chkSaveSrt.Checked
    } catch {
        $lblStatus.Text = "設定ファイルを保存できませんでした: $($_.Exception.Message)"
    }

    $btnRun.Enabled = $false
    $btnCancel.Enabled = $true
    $progressBar.Value = 0
    $lblStatus.Text = "準備中"
    $job = New-Object Mp4ExtractJob
    $script:Job = $job
    $pdfOpt = New-Object Mp4PdfOptions
    $pdfOpt.OutputMode = [string]$cmbPdfMode.SelectedItem
    $pdfOpt.PaperSize = [string]$cmbPaper.SelectedItem
    $pdfOpt.Orientation = [string]$cmbOrient.SelectedItem
    $pdfOpt.Cols = [int]$colsVal
    $pdfOpt.Rows = [int]$rowsVal
    $pdfOpt.MaxPages = [int]$maxPagesVal
    $pdfOpt.MaxSizeMB = [double]$maxMBVal
    $pdfOpt.MaxWidthPx = [int]$maxWVal
    $pdfOpt.JpegQuality = [int]$qualityVal
    $audioOpt = New-Object Mp4AudioOptions
    $audioOpt.ExportAudio = [bool]$chkAudio.Checked
    $audioOpt.AudioFormat = [string]$cmbAudioFmt.SelectedItem
    $audioOpt.Transcribe = [bool]$chkTranscribe.Checked
    $audioOpt.WhisperCliPath = $whisperText
    $audioOpt.WhisperModelPath = $modelText
    $audioOpt.Language = [string]$cmbLang.SelectedItem
    $audioOpt.Threads = [int]$threadsVal
    $audioOpt.SaveSrt = [bool]$chkSaveSrt.Checked
    $job.Start($src, $out, [double]$intervalVal, [string]$cmbUnit.SelectedItem, [double]$thresholdVal, [string]$cmbCompare.SelectedItem, [string]$cmbExtract.SelectedItem, [string]$cmbFormat.SelectedItem, [int]$qualityVal, $ffText, [bool]$chkSub.Checked, $scriptDir, $pdfOpt, $audioOpt)
    $timer.Start()
})

$form.Add_FormClosing({
    if ($null -ne $script:Job -and -not $script:Job.Finished) {
        [FastMp4FrameExtractor]::RequestCancel()
    }
})

[void]$form.ShowDialog()

