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

public class ModernFolderPickerTranscriber {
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

# 音声抽出・ローカル文字起こし（完全オフライン / whisper.cpp）と進捗表示
$transcriberCs = @"
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

// ===================== 音声抽出・ローカル文字起こし（完全オフライン / whisper.cpp） =====================
public class TranscribeOptions {
    public bool ExportAudio = false;
    public string AudioFormat = "mp3";
    public bool Transcribe = true;
    public string FfmpegPath = "";
    public bool IncludeSubfolders = false;
    public string WhisperCliPath = "";
    public string WhisperModelPath = "";
    public string Language = "ja";
    public int Threads = 0;
    public bool SaveSrt = true;

    public TranscribeOptions() { }

    public bool IsWav() {
        if (AudioFormat == null) return false;
        return AudioFormat.Trim().ToLowerInvariant().StartsWith("wav");
    }
}

public class TranscribeAudioResult {
    public bool Ok = false;
    public bool NoAudio = false;
    public bool Cancelled = false;
    public string Message = "";
    public string OutputPath = "";
}

public class TranscribeFileResult {
    public bool Ok = false;
    public bool NoAudio = false;
    public bool Cancelled = false;
    public string Message = "";
    public string TranscriptPath = "";
    public string SrtPath = "";
    public int SegmentCount = 0;
}

public class TranscriberTools {
    private static volatile bool cancelRequested = false;
    private static Process currentProcess = null;
    private static readonly object processLock = new object();
    private static readonly object progressLock = new object();

    // 進捗表示用の状態（GUI のタイマーから読む）
    private static volatile int progressPercent = 0;
    private static volatile string progressText = "待機中";
    private static volatile string lastTimestamp = "";
    private static volatile int usedThreads = 0;
    private static volatile int filePercent = 0;
    private static string currentLabel = "";
    private static string currentDuration = "";
    private static string currentPhase = "";
    private static DateTime fileStart = DateTime.Now;
    private static int fileIndex = 0;
    private static int fileTotal = 0;

    public static int ProgressPercent { get { return progressPercent; } }
    public static string ProgressText { get { RefreshProgressText(); string t = progressText; return t == null ? "" : t; } }
    public static string LastTimestamp { get { string t = lastTimestamp; return t == null ? "" : t; } }
    public static int UsedThreads { get { return usedThreads; } }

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
        return RunProcess(exe, args, null);
    }

    // onLine: 標準出力・標準エラーの 1 行ごとに呼ばれる（進捗の解析用）
    private static ProcResult RunProcess(string exe, string args, Action<string> onLine) {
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
            if (e.Data != null) {
                lock (so) { so.AppendLine(e.Data); }
                NotifyLine(onLine, e.Data);
            }
        };
        p.ErrorDataReceived += delegate(object sender, DataReceivedEventArgs e) {
            if (e.Data != null) {
                lock (se) { if (se.Length < 200000) se.AppendLine(e.Data); }
                NotifyLine(onLine, e.Data);
            }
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


    private static void NotifyLine(Action<string> onLine, string line) {
        if (onLine == null) return;
        try { onLine(line); } catch { }
    }

    private static readonly Regex ProgressRe = new Regex(@"progress\s*=\s*(\d+)\s*%", RegexOptions.IgnoreCase);
    private static readonly Regex StampRe = new Regex(@"\[(\d{1,3}:\d{2}:\d{2})[.,]\d+\s*-->\s*(\d{1,3}:\d{2}:\d{2})[.,]\d+\]");

    // whisper-cli の進捗行 "whisper_print_progress_callback: progress =  34%" から % を取り出す。なければ -1
    public static int ParseProgressPercent(string line) {
        if (string.IsNullOrEmpty(line)) return -1;
        Match m = ProgressRe.Match(line);
        if (!m.Success) return -1;
        int v;
        if (!int.TryParse(m.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out v)) return -1;
        if (v < 0) v = 0;
        if (v > 100) v = 100;
        return v;
    }

    // 発言の時刻行 "[00:14:20.000 --> 00:14:22.500]" から終了時刻 "00:14:22" を取り出す。なければ ""
    public static string ParseSegmentEndTimestamp(string line) {
        if (string.IsNullOrEmpty(line)) return "";
        Match m = StampRe.Match(line);
        if (!m.Success) return "";
        string e = m.Groups[2].Value;
        string[] parts = e.Split(':');
        if (parts.Length != 3) return "";
        return parts[0].PadLeft(2, '0') + ":" + parts[1] + ":" + parts[2];
    }

    // テスト用: 1 行を進捗として反映し、反映されたら true
    public static bool ApplyProgressLine(string line) {
        bool changed = false;
        int p = ParseProgressPercent(line);
        if (p >= 0) {
            filePercent = p;
            changed = true;
        }
        string ts = ParseSegmentEndTimestamp(line);
        if (ts.Length > 0) {
            lastTimestamp = ts;
            changed = true;
        }
        if (changed) {
            lock (progressLock) {
                if (fileTotal > 0) progressPercent = (int)Math.Floor(100.0 * (fileIndex - 1 + filePercent / 100.0) / fileTotal);
                else progressPercent = filePercent;
                if (progressPercent > 100) progressPercent = 100;
            }
            RefreshProgressText();
        }
        return changed;
    }

    // 0 以下なら自動: CPU 論理コア数の半分（最低 4・最大 12）
    public static int ComputeEffectiveThreads(int threads) {
        if (threads > 0) return threads;
        int half = Environment.ProcessorCount / 2;
        return Math.Max(4, Math.Min(12, half));
    }

    private static string FormatElapsed(TimeSpan ts) {
        int h = (int)ts.TotalHours;
        return h.ToString("00", CultureInfo.InvariantCulture) + ":" + ts.Minutes.ToString("00", CultureInfo.InvariantCulture) + ":" + ts.Seconds.ToString("00", CultureInfo.InvariantCulture);
    }

    public static void BeginFile(string label, int index, int total, string duration) {
        lock (progressLock) {
            currentLabel = label;
            currentDuration = duration == null ? "" : duration;
            currentPhase = "準備中";
            fileStart = DateTime.Now;
            fileIndex = index;
            fileTotal = total;
            lastTimestamp = "";
            filePercent = 0;
            progressPercent = total > 0 ? (int)Math.Floor(100.0 * (index - 1) / total) : 0;
        }
        RefreshProgressText();
    }

    public static void SetPhase(string phase) {
        lock (progressLock) { currentPhase = phase; }
        RefreshProgressText();
    }

    private static void RefreshProgressText() {
        lock (progressLock) {
            if (currentLabel.Length == 0) return;
            string head = currentLabel;
            if (fileTotal > 1) head = "(" + fileIndex.ToString(CultureInfo.InvariantCulture) + "/" + fileTotal.ToString(CultureInfo.InvariantCulture) + ") " + head;
            string s = head + " : " + currentPhase;
            if (currentPhase == "文字起こし中") {
                s += " " + filePercent.ToString(CultureInfo.InvariantCulture) + "%";
                string lt = lastTimestamp;
                s += " (処理済み " + (string.IsNullOrEmpty(lt) ? "--:--:--" : lt);
                s += " / 動画 " + (string.IsNullOrEmpty(currentDuration) ? "--:--:--" : currentDuration);
                s += " | 経過 " + FormatElapsed(DateTime.Now - fileStart) + ")";
            }
            progressText = s;
        }
    }

    private static void OnWhisperLine(string line) {
        ApplyProgressLine(line);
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
    public static TranscribeAudioResult ExtractAudio(string ffmpegPath, string videoPath, string outputPath, string format) {
        TranscribeAudioResult res = new TranscribeAudioResult();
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
    public static TranscribeAudioResult MakeWhisperWav(string ffmpegPath, string videoPath, string wavPath) {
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
        if (usedThreads > 0) sb.Append("使用スレッド数: " + usedThreads.ToString(CultureInfo.InvariantCulture) + "\r\n");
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
    public static TranscribeFileResult RunWhisperTranscribe(string ffmpegPath, string whisperCli, string modelPath, string videoPath, string outputDir, string baseName, string language, int threads, bool saveSrt) {
        TranscribeFileResult res = new TranscribeFileResult();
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
            SetPhase("音声を準備中");
            TranscribeAudioResult wav = MakeWhisperWav(ffmpegPath, videoPath, tempWav);
            if (wav.Cancelled) { res.Cancelled = true; res.Message = "キャンセルされました。"; return res; }
            if (wav.NoAudio) { res.NoAudio = true; res.Message = "音声ストリームがないため文字起こしをスキップしました。"; return res; }
            if (!wav.Ok) { res.Message = "文字起こし用の音声準備に失敗しました: " + wav.Message; return res; }

            string lang = string.IsNullOrEmpty(language) ? "ja" : language.Trim();
            StringBuilder args = new StringBuilder();
            args.Append("-m " + Quote(modelPath) + " -f " + Quote(tempWav) + " -l " + Quote(lang));
            int eff = ComputeEffectiveThreads(threads);
            usedThreads = eff;
            args.Append(" -t " + eff.ToString(CultureInfo.InvariantCulture));
            args.Append(" -pp");
            args.Append(" -osrt -of " + Quote(outPrefix));
            TryDelete(srtPath);
            lastTimestamp = "";
            SetPhase("文字起こし中");
            ProcResult r = RunProcess(whisperCli, args.ToString(), OnWhisperLine);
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

    public static void ResetProgress() {
        lock (progressLock) {
            currentLabel = "";
            currentPhase = "";
            progressPercent = 0;
            filePercent = 0;
            lastTimestamp = "";
            progressText = "準備中";
        }
    }

    public static void SetFinalText(string text) {
        lock (progressLock) {
            currentLabel = "";
            progressText = text == null ? "" : text;
        }
    }

    public static void CompleteFile(int index, int total) {
        lock (progressLock) {
            if (total > 0) progressPercent = (int)Math.Floor(100.0 * index / total);
        }
    }

    public static void SetProgressDone() {
        progressPercent = 100;
    }
}

public class TranscribeSummary {
    public int FileCount;
    public int TranscriptCount;
    public int AudioCount;
    public int SrtCount;
    public int WarningCount;
    public int ErrorCount;
    public bool Cancelled;
    public double ElapsedSec;
    public string LogPath = "";
    public string Message = "";
    public int UsedThreads;
    public List<string> TranscriptFiles = new List<string>();
    public List<string> AudioFiles = new List<string>();
}

public class TranscriberEngine {
    public static readonly string[] MediaExtensions = new string[] { ".mp4", ".mkv", ".mov", ".avi", ".webm", ".m4v", ".wmv", ".wav", ".mp3", ".m4a", ".flac", ".aac", ".ogg" };

    public static bool IsMediaExt(string ext) {
        if (string.IsNullOrEmpty(ext)) return false;
        string e = ext.ToLowerInvariant();
        foreach (string m in MediaExtensions) {
            if (e == m) return true;
        }
        return false;
    }

    public static string FindFfmpeg(string userPath, string scriptDir) {
        if (!string.IsNullOrEmpty(userPath)) {
            string u = userPath.Trim().Trim('"');
            if (u.Length > 0 && File.Exists(u)) return Path.GetFullPath(u);
        }
        if (!string.IsNullOrEmpty(scriptDir)) {
            string[] rel = new string[] { "ffmpeg.exe", Path.Combine("ffmpeg", "ffmpeg.exe"), Path.Combine("bin", "ffmpeg.exe"), "ffmpeg" };
            foreach (string r in rel) {
                string p = Path.Combine(scriptDir, r);
                if (File.Exists(p)) return p;
            }
        }
        string pathEnv = Environment.GetEnvironmentVariable("PATH");
        if (!string.IsNullOrEmpty(pathEnv)) {
            string[] dirs = pathEnv.Split(Path.PathSeparator);
            string[] names = new string[] { "ffmpeg.exe", "ffmpeg" };
            foreach (string d in dirs) {
                string dir = d.Trim().Trim('"');
                if (dir.Length == 0) continue;
                foreach (string n in names) {
                    try {
                        string full = Path.Combine(dir, n);
                        if (File.Exists(full)) return full;
                    } catch { }
                }
            }
        }
        string[] common = new string[] { @"C:\ffmpeg\bin\ffmpeg.exe", @"C:\ffmpeg\ffmpeg.exe", @"C:\Program Files\ffmpeg\bin\ffmpeg.exe" };
        foreach (string c in common) {
            if (File.Exists(c)) return c;
        }
        return "";
    }

    public static List<string> CollectMedia(string inputPath, bool includeSubfolders) {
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
            if (IsMediaExt(Path.GetExtension(f))) list.Add(Path.GetFullPath(f));
        }
        return list;
    }

    private static void AppendLog(string logPath, string text) {
        File.AppendAllText(logPath, text, new UTF8Encoding(true));
    }

    private static string SafeBaseName(string path, string inputRoot, string outputDir, Dictionary<string, int> used) {
        string b = Path.GetFileNameWithoutExtension(path);
        string key = b.ToLowerInvariant();
        if (used.ContainsKey(key)) {
            // 同名ファイル（別フォルダ）の衝突を避ける
            used[key] = used[key] + 1;
            b = b + "_" + used[key].ToString(CultureInfo.InvariantCulture);
        } else {
            used[key] = 1;
        }
        return b;
    }

    // ヘッドレス入口。options.Transcribe / ExportAudio のどちらかが true であること。
    public static TranscribeSummary Run(string inputPath, string outputDir, TranscribeOptions options, string scriptDir) {
        Stopwatch sw = Stopwatch.StartNew();
        TranscribeSummary sum = new TranscribeSummary();
        TranscriberTools.ResetProgress();
        try {
            if (options == null) options = new TranscribeOptions();
            if (string.IsNullOrEmpty(inputPath)) throw new ArgumentException("入力（ファイルまたはフォルダ）を指定してください。");
            if (string.IsNullOrEmpty(outputDir)) throw new ArgumentException("保存先フォルダを指定してください。");
            if (!options.Transcribe && !options.ExportAudio) throw new ArgumentException("「ローカル文字起こしを実行する」か「音声ファイルも書き出す」のどちらかを選んでください。");
            if (File.Exists(outputDir)) throw new IOException("保存先に同じ名前のファイルがあるため、フォルダを作成できません: " + outputDir);

            string ff = FindFfmpeg(options.FfmpegPath, scriptDir);
            if (string.IsNullOrEmpty(ff)) {
                throw new FileNotFoundException("ffmpeg.exe が見つかりません。ffmpeg をインストールして PATH を通すか、スクリプトと同じフォルダに ffmpeg.exe を置くか、「ffmpeg.exe」欄で場所を指定してください。");
            }
            string whisperCli = "";
            string whisperModel = "";
            if (options.Transcribe) {
                whisperCli = TranscriberTools.FindWhisperCli(options.WhisperCliPath, scriptDir);
                if (whisperCli.Length == 0) throw new FileNotFoundException("whisper-cli.exe が見つかりません。whisper.cpp の whisper-cli.exe を、このスクリプトと同じフォルダに置くか、「whisper-cli.exe」欄で場所を指定してください。");
                whisperModel = TranscriberTools.FindWhisperModel(options.WhisperModelPath, scriptDir);
                if (whisperModel.Length == 0) throw new FileNotFoundException("whisper のモデルファイル (.bin) が見つかりません。ggml-*.bin をこのスクリプトと同じフォルダか models フォルダに置くか、「モデル (.bin)」欄で場所を指定してください。");
            }
            int effThreads = TranscriberTools.ComputeEffectiveThreads(options.Threads);
            sum.UsedThreads = effThreads;

            if (!Directory.Exists(outputDir)) Directory.CreateDirectory(outputDir);
            List<string> files = CollectMedia(inputPath, options.IncludeSubfolders);
            sum.FileCount = files.Count;
            string logPath = Path.Combine(outputDir, "transcribe_log.txt");
            sum.LogPath = logPath;
            if (files.Count == 0) {
                sum.Message = "対象のファイル（.mp4 / .mkv / .mov / .avi / .webm / .m4v / .wmv / .wav / .mp3 / .m4a / .flac / .aac / .ogg）が見つかりませんでした。";
                TranscriberTools.SetFinalText(sum.Message);
                return sum;
            }

            StringBuilder head = new StringBuilder();
            head.Append("==== 文字起こし処理 " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) + " ====\r\n");
            head.Append("入力: " + inputPath + "\r\n");
            head.Append("保存先: " + outputDir + "\r\n");
            head.Append("ffmpeg: " + ff + "\r\n");
            head.Append("ローカル文字起こし (whisper.cpp): " + (options.Transcribe ? "する" : "しない") + "\r\n");
            if (options.Transcribe) {
                head.Append("whisper-cli: " + whisperCli + "\r\n");
                head.Append("モデル: " + whisperModel + "\r\n");
                head.Append("言語: " + options.Language + " / 使用スレッド数: " + effThreads.ToString(CultureInfo.InvariantCulture) + (options.Threads > 0 ? "" : " (自動)") + " / SRT保存: " + (options.SaveSrt ? "する" : "しない") + "\r\n");
            }
            head.Append("音声ファイル書き出し: " + (options.ExportAudio ? ("する (" + (options.IsWav() ? "wav 16kHz モノラル" : "mp3 128kbps") + ")") : "しない") + "\r\n");
            head.Append("対象ファイル数: " + files.Count.ToString(CultureInfo.InvariantCulture) + "\r\n");
            File.WriteAllText(logPath, head.ToString(), new UTF8Encoding(true));

            Dictionary<string, int> used = new Dictionary<string, int>();
            int index = 0;
            foreach (string f in files) {
                index++;
                if (TranscriberTools.IsCancelRequested) { sum.Cancelled = true; break; }
                string label = Path.GetFileName(f);
                string baseName = SafeBaseName(f, inputPath, outputDir, used);
                string duration = TranscriberTools.GetDurationText(ff, f);
                TranscriberTools.BeginFile(label, index, files.Count, duration);

                if (options.ExportAudio && !TranscriberTools.IsCancelRequested) {
                    bool wav = options.IsWav();
                    string ext = wav ? ".wav" : ".mp3";
                    string audioPath = Path.Combine(outputDir, baseName + ext);
                    if (string.Equals(Path.GetFullPath(audioPath), Path.GetFullPath(f), StringComparison.OrdinalIgnoreCase)) {
                        audioPath = Path.Combine(outputDir, baseName + "_audio" + ext);
                    }
                    TranscriberTools.SetPhase("音声ファイルを書き出し中");
                    TranscribeAudioResult ar = TranscriberTools.ExtractAudio(ff, f, audioPath, wav ? "wav" : "mp3");
                    if (ar.Cancelled) {
                        sum.Cancelled = true;
                        AppendLog(logPath, "[" + label + "] 音声の書き出しをキャンセルしました\r\n");
                    } else if (ar.NoAudio) {
                        sum.WarningCount++;
                        AppendLog(logPath, "[" + label + "] 警告: 音声ストリームがないため音声ファイルを書き出しませんでした\r\n");
                    } else if (ar.Ok) {
                        sum.AudioCount++;
                        sum.AudioFiles.Add(audioPath);
                        AppendLog(logPath, "[" + label + "] 音声出力: " + Path.GetFileName(audioPath) + "\r\n");
                    } else {
                        sum.WarningCount++;
                        AppendLog(logPath, "[" + label + "] 警告: " + ar.Message + "\r\n");
                    }
                }

                if (options.Transcribe && !sum.Cancelled && !TranscriberTools.IsCancelRequested) {
                    TranscribeFileResult tr = TranscriberTools.RunWhisperTranscribe(ff, whisperCli, whisperModel, f, outputDir, baseName, options.Language, options.Threads, options.SaveSrt);
                    if (tr.Cancelled) {
                        sum.Cancelled = true;
                        AppendLog(logPath, "[" + label + "] 文字起こしをキャンセルしました\r\n");
                    } else if (tr.NoAudio) {
                        sum.WarningCount++;
                        AppendLog(logPath, "[" + label + "] 警告: 音声ストリームがないため文字起こしをスキップしました\r\n");
                    } else if (tr.Ok) {
                        sum.TranscriptCount++;
                        sum.TranscriptFiles.Add(tr.TranscriptPath);
                        string srtInfo = "";
                        if (tr.SrtPath.Length > 0) { sum.SrtCount++; srtInfo = " / SRT: " + Path.GetFileName(tr.SrtPath); }
                        AppendLog(logPath, "[" + label + "] 文字起こし出力: " + Path.GetFileName(tr.TranscriptPath) + " (発言 " + tr.SegmentCount.ToString(CultureInfo.InvariantCulture) + " 件)" + srtInfo + "\r\n");
                    } else {
                        sum.ErrorCount++;
                        AppendLog(logPath, "[" + label + "] エラー: " + tr.Message + "\r\n");
                    }
                }
                if (sum.Cancelled || TranscriberTools.IsCancelRequested) { sum.Cancelled = true; break; }
                TranscriberTools.CompleteFile(index, files.Count);
            }

            sw.Stop();
            sum.ElapsedSec = sw.Elapsed.TotalSeconds;
            StringBuilder msg = new StringBuilder();
            msg.Append(sum.Cancelled ? "キャンセルしました。" : "処理が完了しました。");
            msg.Append("\n対象ファイル: " + sum.FileCount.ToString(CultureInfo.InvariantCulture) + " 件");
            if (options.Transcribe) msg.Append("\n文字起こし: " + sum.TranscriptCount.ToString(CultureInfo.InvariantCulture) + " 件");
            if (options.Transcribe && options.SaveSrt) msg.Append("\nSRT 字幕: " + sum.SrtCount.ToString(CultureInfo.InvariantCulture) + " 件");
            if (options.ExportAudio) msg.Append("\n音声ファイル: " + sum.AudioCount.ToString(CultureInfo.InvariantCulture) + " 件");
            if (sum.WarningCount > 0) msg.Append("\n警告: " + sum.WarningCount.ToString(CultureInfo.InvariantCulture) + " 件（処理ログを確認してください）");
            if (sum.ErrorCount > 0) msg.Append("\nエラー: " + sum.ErrorCount.ToString(CultureInfo.InvariantCulture) + " 件（処理ログを確認してください）");
            msg.Append("\n所要時間: " + sum.ElapsedSec.ToString("0.0", CultureInfo.InvariantCulture) + " 秒");
            msg.Append("\n保存先: " + outputDir);
            sum.Message = msg.ToString();
            AppendLog(logPath, "結果: 文字起こし " + sum.TranscriptCount.ToString(CultureInfo.InvariantCulture) + " 件 / 音声 " + sum.AudioCount.ToString(CultureInfo.InvariantCulture) + " 件 / 警告 " + sum.WarningCount.ToString(CultureInfo.InvariantCulture) + " 件 / エラー " + sum.ErrorCount.ToString(CultureInfo.InvariantCulture) + " 件" + (sum.Cancelled ? " / キャンセル" : "") + " / 所要 " + sum.ElapsedSec.ToString("0.0", CultureInfo.InvariantCulture) + " 秒\r\n");
            TranscriberTools.SetFinalText(sum.Cancelled ? "キャンセルしました" : "完了");
            if (!sum.Cancelled) TranscriberTools.SetProgressDone();
            return sum;
        } catch (Exception ex) {
            if (TranscriberTools.IsCancelRequested) {
                sum.Cancelled = true;
                sum.Message = "キャンセルしました。";
                return sum;
            }
            sum.ErrorCount++;
            sum.Message = ex.Message;
            TranscriberTools.SetFinalText("エラー: " + ex.Message);
            throw;
        }
    }
}

public class TranscribeJob {
    private Thread worker;
    public volatile bool Finished = false;
    public volatile string ErrorMessage = "";
    public TranscribeSummary Result = null;

    public void Start(string inputPath, string outputDir, TranscribeOptions options, string scriptDir) {
        Finished = false;
        ErrorMessage = "";
        Result = null;
        TranscriberTools.ResetCancel();
        worker = new Thread(delegate() {
            try {
                Result = TranscriberEngine.Run(inputPath, outputDir, options, scriptDir);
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

Add-Type -TypeDefinition $transcriberCs -Language CSharp

$scriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$configPath = Join-Path $scriptDir "mp4_transcriber.config.json"
$script:ConfigLoadWarning = $null

function Load-TranscriberConfig {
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

function Save-TranscriberConfig {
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

# --- 入手先ヘルプ（クリックできるリンク付きダイアログ） ---
function New-Mp4TranscriberHelpDialog {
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
        $intro.Text = "音声の取り出しには ffmpeg.exe が必要です。次のリンクから入手できます（リンクをクリックするとブラウザーで開きます）。"
        $links = @(
            @{ Text = "ffmpeg Windows ビルド（gyan.dev）"; Url = "https://www.gyan.dev/ffmpeg/builds/" }
        )
        $noteText = "winget を使う場合は、PowerShell かコマンドプロンプトで次を実行します。" + [Environment]::NewLine + "    winget install Gyan.FFmpeg" + [Environment]::NewLine + [Environment]::NewLine + "ffmpeg.exe は、このスクリプトと同じフォルダ（またはその中の ffmpeg / bin フォルダ）に置くと自動で見つかります。「ffmpeg.exe」欄の「参照...」で場所を指定することもできます。"
        $noteHeight = 110
    } else {
        $dlg.Text = "whisper.cpp とモデルの入手先"
        $intro.Text = "ローカル文字起こしには、whisper.cpp 本体（whisper-cli.exe）と音声モデル（.bin）が 1 つ必要です。次のリンクから入手できます（リンクをクリックするとブラウザーで開きます）。"
        $links = @(
            @{ Text = "whisper.cpp 本体（Windows x64 ZIP）"; Url = "https://github.com/ggml-org/whisper.cpp/releases/download/b5907/whisper-bin-x64.zip" },
            @{ Text = "whisper.cpp リリースページ"; Url = "https://github.com/ggml-org/whisper.cpp/releases/tag/b5907" },
            @{ Text = "音声モデル一覧（Hugging Face）"; Url = "https://huggingface.co/ggerganov/whisper.cpp/tree/main" }
        )
        $noteText = "CPU で使うときのモデルの目安:" + [Environment]::NewLine + "    ggml-small-q5_1.bin（約190MB・CPU高速）" + [Environment]::NewLine + "    ggml-base.bin（約148MB・最速）" + [Environment]::NewLine + "    ggml-large-v3-turbo-q5_0.bin（約574MB・高精度だがCPUでは重め）" + [Environment]::NewLine + [Environment]::NewLine + "ダウンロードした .bin は、解凍した whisper-cli.exe（同梱 .dll ごと）と同じフォルダか models フォルダに置くか「参照...」で指定すると、完全オフラインで文字起こしできます。"
        $noteHeight = 140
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

function Show-Mp4TranscriberHelpDialog {
    param(
        [ValidateSet("whisper", "ffmpeg")]
        [string]$Kind = "whisper"
    )
    $dlg = $null
    try {
        $dlg = New-Mp4TranscriberHelpDialog -Kind $Kind
        [void]$dlg.ShowDialog()
    } catch {
        [System.Windows.Forms.MessageBox]::Show("ヘルプ画面を表示できませんでした。" + [Environment]::NewLine + $_.Exception.Message, "ヘルプ") | Out-Null
    } finally {
        if ($null -ne $dlg) { $dlg.Dispose() }
    }
}

function New-TrLabel {
    param([string]$Text, [int]$X, [int]$Y, [int]$W, [int]$H = 20)
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $Text
    $l.Location = New-Object System.Drawing.Point($X, $Y)
    $l.Size = New-Object System.Drawing.Size($W, $H)
    return $l
}

function New-TrButton {
    param([string]$Text, [int]$X, [int]$Y, [int]$W, [int]$H = 25)
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text
    $b.Location = New-Object System.Drawing.Point($X, $Y)
    $b.Size = New-Object System.Drawing.Size($W, $H)
    return $b
}
# --- GUI フォーム構築（表示はしない。テストでは画面外に表示して配置を確認できる） ---
function New-Mp4TranscriberForm {
    $cfg = Load-TranscriberConfig

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "動画・音声の文字起こしツール (whisper.cpp・完全オフライン)"
    $form.Font = New-Object System.Drawing.Font("Yu Gothic UI", 9)
    $form.StartPosition = "CenterScreen"
    $form.FormBorderStyle = "FixedDialog"
    $form.MaximizeBox = $false
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::None
    $form.ClientSize = New-Object System.Drawing.Size(660, 500)

    $form.Controls.Add((New-TrLabel -Text "入力 (ファイル/フォルダ):" -X 15 -Y 18 -W 132))

    $txtSrc = New-Object System.Windows.Forms.TextBox
    $txtSrc.Location = New-Object System.Drawing.Point(150, 15)
    $txtSrc.Size = New-Object System.Drawing.Size(300, 22)
    $txtSrc.Text = [string](Get-CfgValue -Cfg $cfg -Name "InputPath" -Default "")
    $form.Controls.Add($txtSrc)

    $btnSrcFile = New-TrButton -Text "ファイル選択..." -X 456 -Y 13 -W 96
    $btnSrcFile.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Title = "動画・音声ファイルを選択してください"
        $dlg.Filter = "動画・音声ファイル (*.mp4;*.mkv;*.mov;*.avi;*.webm;*.m4v;*.wmv;*.wav;*.mp3;*.m4a;*.flac;*.aac;*.ogg)|*.mp4;*.mkv;*.mov;*.avi;*.webm;*.m4v;*.wmv;*.wav;*.mp3;*.m4a;*.flac;*.aac;*.ogg|すべてのファイル (*.*)|*.*"
        $cur = $txtSrc.Text.Trim()
        if ($cur -and (Test-Path -LiteralPath $cur -PathType Leaf)) { $dlg.InitialDirectory = Split-Path -Parent $cur }
        elseif ($cur -and (Test-Path -LiteralPath $cur -PathType Container)) { $dlg.InitialDirectory = $cur }
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $txtSrc.Text = $dlg.FileName }
    }.GetNewClosure())
    $form.Controls.Add($btnSrcFile)

    $btnSrcDir = New-TrButton -Text "フォルダ選択..." -X 556 -Y 13 -W 90
    $btnSrcDir.Add_Click({
        $selected = [ModernFolderPickerTranscriber]::ShowDialog("動画・音声ファイルを含むフォルダを選択してください", $txtSrc.Text.Trim())
        if ($selected) { $txtSrc.Text = $selected }
    }.GetNewClosure())
    $form.Controls.Add($btnSrcDir)

    $chkSub = New-Object System.Windows.Forms.CheckBox
    $chkSub.Text = "サブフォルダも含める"
    $chkSub.Location = New-Object System.Drawing.Point(150, 42)
    $chkSub.Size = New-Object System.Drawing.Size(220, 22)
    $chkSub.Checked = [bool](Get-CfgValue -Cfg $cfg -Name "IncludeSubfolders" -Default $false)
    $form.Controls.Add($chkSub)

    $form.Controls.Add((New-TrLabel -Text "保存先フォルダ:" -X 15 -Y 73 -W 132))

    $txtOut = New-Object System.Windows.Forms.TextBox
    $txtOut.Location = New-Object System.Drawing.Point(150, 70)
    $txtOut.Size = New-Object System.Drawing.Size(394, 22)
    $txtOut.Text = [string](Get-CfgValue -Cfg $cfg -Name "OutDir" -Default "")
    $form.Controls.Add($txtOut)

    $btnOut = New-TrButton -Text "参照..." -X 550 -Y 68 -W 96
    $btnOut.Add_Click({
        $selected = [ModernFolderPickerTranscriber]::ShowDialog("保存先フォルダを選択してください", $txtOut.Text.Trim())
        if ($selected) { $txtOut.Text = $selected }
    }.GetNewClosure())
    $form.Controls.Add($btnOut)

    $grp = New-Object System.Windows.Forms.GroupBox
    $grp.Text = "文字起こし設定（完全オフライン / whisper.cpp）"
    $grp.Location = New-Object System.Drawing.Point(15, 102)
    $grp.Size = New-Object System.Drawing.Size(631, 262)
    $form.Controls.Add($grp)

    $tip = New-Object System.Windows.Forms.ToolTip

    # ffmpeg
    $grp.Controls.Add((New-TrLabel -Text "ffmpeg.exe:" -X 12 -Y 27 -W 106))
    $txtFf = New-Object System.Windows.Forms.TextBox
    $txtFf.Location = New-Object System.Drawing.Point(120, 24)
    $txtFf.Size = New-Object System.Drawing.Size(362, 22)
    $ffSaved = [string](Get-CfgValue -Cfg $cfg -Name "FfmpegPath" -Default "")
    if (-not $ffSaved) { try { $ffSaved = [TranscriberEngine]::FindFfmpeg("", $scriptDir) } catch { $ffSaved = "" } }
    $txtFf.Text = $ffSaved
    $grp.Controls.Add($txtFf)
    $btnFf = New-TrButton -Text "参照..." -X 488 -Y 22 -W 80
    $btnFf.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Title = "ffmpeg.exe を選択してください"
        $dlg.Filter = "ffmpeg (ffmpeg.exe)|ffmpeg.exe|実行ファイル (*.exe)|*.exe|すべてのファイル (*.*)|*.*"
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $txtFf.Text = $dlg.FileName }
    }.GetNewClosure())
    $grp.Controls.Add($btnFf)
    $btnFfHelp = New-TrButton -Text "?" -X 574 -Y 22 -W 40
    $btnFfHelp.Add_Click({ Show-Mp4TranscriberHelpDialog -Kind "ffmpeg" })
    $grp.Controls.Add($btnFfHelp)
    $tip.SetToolTip($btnFfHelp, "ffmpeg.exe の入手先を表示します")

    # whisper-cli
    $grp.Controls.Add((New-TrLabel -Text "whisper-cli.exe:" -X 12 -Y 59 -W 106))
    $txtWhisper = New-Object System.Windows.Forms.TextBox
    $txtWhisper.Location = New-Object System.Drawing.Point(120, 56)
    $txtWhisper.Size = New-Object System.Drawing.Size(362, 22)
    $txtWhisper.Text = [string](Get-CfgValue -Cfg $cfg -Name "WhisperCliPath" -Default "")
    $grp.Controls.Add($txtWhisper)
    $btnWhisper = New-TrButton -Text "参照..." -X 488 -Y 54 -W 80
    $btnWhisper.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Title = "whisper-cli.exe を選択してください"
        $dlg.Filter = "whisper-cli (whisper-cli.exe;main.exe)|whisper-cli.exe;main.exe|実行ファイル (*.exe)|*.exe|すべてのファイル (*.*)|*.*"
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $txtWhisper.Text = $dlg.FileName }
    }.GetNewClosure())
    $grp.Controls.Add($btnWhisper)
    $btnWhisperHelp = New-TrButton -Text "?" -X 574 -Y 54 -W 40
    $btnWhisperHelp.Add_Click({ Show-Mp4TranscriberHelpDialog -Kind "whisper" })
    $grp.Controls.Add($btnWhisperHelp)
    $tip.SetToolTip($btnWhisperHelp, "whisper.cpp とモデルの入手先を表示します")

    # model
    $grp.Controls.Add((New-TrLabel -Text "モデル (.bin):" -X 12 -Y 91 -W 106))
    $txtModel = New-Object System.Windows.Forms.TextBox
    $txtModel.Location = New-Object System.Drawing.Point(120, 88)
    $txtModel.Size = New-Object System.Drawing.Size(362, 22)
    $txtModel.Text = [string](Get-CfgValue -Cfg $cfg -Name "WhisperModelPath" -Default "")
    $grp.Controls.Add($txtModel)
    $btnModel = New-TrButton -Text "参照..." -X 488 -Y 86 -W 80
    $btnModel.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Title = "whisper のモデル (.bin) を選択してください"
        $dlg.Filter = "whisper モデル (*.bin)|*.bin|すべてのファイル (*.*)|*.*"
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $txtModel.Text = $dlg.FileName }
    }.GetNewClosure())
    $grp.Controls.Add($btnModel)
    $btnModelHelp = New-TrButton -Text "?" -X 574 -Y 86 -W 40
    $btnModelHelp.Add_Click({ Show-Mp4TranscriberHelpDialog -Kind "whisper" })
    $grp.Controls.Add($btnModelHelp)
    $tip.SetToolTip($btnModelHelp, "whisper.cpp とモデルの入手先を表示します")

    # language / threads
    $grp.Controls.Add((New-TrLabel -Text "言語:" -X 12 -Y 123 -W 44))
    $cmbLang = New-Object System.Windows.Forms.ComboBox
    $cmbLang.DropDownStyle = "DropDown"
    $cmbLang.Location = New-Object System.Drawing.Point(58, 120)
    $cmbLang.Size = New-Object System.Drawing.Size(80, 22)
    foreach ($lg in @("ja", "en", "auto", "zh", "ko")) { [void]$cmbLang.Items.Add($lg) }
    $cmbLang.Text = [string](Get-CfgValue -Cfg $cfg -Name "WhisperLanguage" -Default "ja")
    $grp.Controls.Add($cmbLang)
    $tip.SetToolTip($cmbLang, "音声の言語です。ja=日本語、en=英語、auto=自動判定")

    $grp.Controls.Add((New-TrLabel -Text "スレッド数:" -X 156 -Y 123 -W 76))
    $txtThreads = New-Object System.Windows.Forms.TextBox
    $txtThreads.Location = New-Object System.Drawing.Point(234, 120)
    $txtThreads.Size = New-Object System.Drawing.Size(50, 22)
    $txtThreads.Text = [string](Get-CfgValue -Cfg $cfg -Name "WhisperThreads" -Default "0")
    $grp.Controls.Add($txtThreads)
    $threadTip = "0=自動: CPU論理コア数の半分・最低4〜最大12を使用"
    $tip.SetToolTip($txtThreads, $threadTip)
    $grp.Controls.Add((New-TrLabel -Text $threadTip -X 292 -Y 123 -W 322))

    $grp.Controls.Add((New-TrLabel -Text "whisper.cpp とモデルは、このスクリプトと同じフォルダか models フォルダに置くと自動で見つかります。" -X 12 -Y 150 -W 602))

    $chkTranscribe = New-Object System.Windows.Forms.CheckBox
    $chkTranscribe.Text = "ローカル文字起こしを実行する (whisper.cpp)"
    $chkTranscribe.Location = New-Object System.Drawing.Point(12, 176)
    $chkTranscribe.Size = New-Object System.Drawing.Size(380, 22)
    $chkTranscribe.Checked = [bool](Get-CfgValue -Cfg $cfg -Name "Transcribe" -Default $true)
    $grp.Controls.Add($chkTranscribe)

    $chkSaveSrt = New-Object System.Windows.Forms.CheckBox
    $chkSaveSrt.Text = "SRT 字幕ファイル (.srt) も保存する"
    $chkSaveSrt.Location = New-Object System.Drawing.Point(12, 202)
    $chkSaveSrt.Size = New-Object System.Drawing.Size(380, 22)
    $chkSaveSrt.Checked = [bool](Get-CfgValue -Cfg $cfg -Name "SaveSrt" -Default $true)
    $grp.Controls.Add($chkSaveSrt)

    $chkAudio = New-Object System.Windows.Forms.CheckBox
    $chkAudio.Text = "音声ファイルも書き出す"
    $chkAudio.Location = New-Object System.Drawing.Point(12, 228)
    $chkAudio.Size = New-Object System.Drawing.Size(190, 22)
    $chkAudio.Checked = [bool](Get-CfgValue -Cfg $cfg -Name "ExportAudio" -Default $false)
    $grp.Controls.Add($chkAudio)

    $grp.Controls.Add((New-TrLabel -Text "音声形式:" -X 215 -Y 231 -W 65))
    $cmbAudioFmt = New-Object System.Windows.Forms.ComboBox
    $cmbAudioFmt.DropDownStyle = "DropDownList"
    $cmbAudioFmt.Location = New-Object System.Drawing.Point(282, 228)
    $cmbAudioFmt.Size = New-Object System.Drawing.Size(180, 22)
    [void]$cmbAudioFmt.Items.Add("mp3 (128kbps)")
    [void]$cmbAudioFmt.Items.Add("wav (16kHz モノラル)")
    $audioFmtSaved = [string](Get-CfgValue -Cfg $cfg -Name "AudioFormat" -Default "mp3 (128kbps)")
    $cmbAudioFmt.SelectedIndex = 0
    if ($cmbAudioFmt.Items.Contains($audioFmtSaved)) { $cmbAudioFmt.SelectedItem = $audioFmtSaved }
    elseif ($audioFmtSaved.ToLower().StartsWith("wav")) { $cmbAudioFmt.SelectedIndex = 1 }
    $grp.Controls.Add($cmbAudioFmt)

    $progressBar = New-Object System.Windows.Forms.ProgressBar
    $progressBar.Location = New-Object System.Drawing.Point(15, 374)
    $progressBar.Size = New-Object System.Drawing.Size(631, 20)
    $progressBar.Minimum = 0
    $progressBar.Maximum = 100
    $form.Controls.Add($progressBar)

    $lblStatus = New-Object System.Windows.Forms.Label
    $lblStatus.Text = "待機中"
    if ($script:ConfigLoadWarning) { $lblStatus.Text = $script:ConfigLoadWarning }
    elseif (-not $txtFf.Text) { $lblStatus.Text = "ffmpeg.exe が見つかりません。場所を指定してください。" }
    $lblStatus.Location = New-Object System.Drawing.Point(15, 400)
    $lblStatus.Size = New-Object System.Drawing.Size(631, 40)
    $form.Controls.Add($lblStatus)

    $btnRun = New-TrButton -Text "文字起こしを実行" -X 150 -Y 450 -W 180 -H 36
    $form.Controls.Add($btnRun)
    $btnCancel = New-TrButton -Text "キャンセル" -X 350 -Y 450 -W 140 -H 36
    $btnCancel.Enabled = $false
    $form.Controls.Add($btnCancel)

    $script:TrJob = $null
    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 250
    $timer.Add_Tick({
        $pct = [TranscriberTools]::ProgressPercent
        if ($pct -lt 0) { $pct = 0 }
        if ($pct -gt 100) { $pct = 100 }
        $progressBar.Value = $pct
        $lblStatus.Text = [TranscriberTools]::ProgressText
        if ($null -ne $script:TrJob -and $script:TrJob.Finished) {
            $timer.Stop()
            $btnRun.Enabled = $true
            $btnCancel.Enabled = $false
            if ($script:TrJob.ErrorMessage) {
                $lblStatus.Text = "エラー発生"
                $progressBar.Value = 0
                [System.Windows.Forms.MessageBox]::Show("処理中にエラーが発生しました:" + [Environment]::NewLine + $script:TrJob.ErrorMessage, "エラー") | Out-Null
            } elseif ($null -ne $script:TrJob.Result) {
                $res = $script:TrJob.Result
                $lblStatus.Text = ($res.Message -split [char]10)[0].Trim()
                $title = if ($res.Cancelled) { "キャンセル" } else { "完了" }
                [System.Windows.Forms.MessageBox]::Show($res.Message, $title) | Out-Null
            }
            $script:TrJob = $null
        }
    }.GetNewClosure())

    $btnCancel.Add_Click({
        $btnCancel.Enabled = $false
        $lblStatus.Text = "キャンセルしています..."
        [TranscriberTools]::RequestCancel()
    }.GetNewClosure())

    $btnRun.Add_Click({
        $nl = [Environment]::NewLine
        $src = $txtSrc.Text.Trim().Trim('"')
        $out = $txtOut.Text.Trim().Trim('"')
        if (-not $src -or -not (Test-Path -LiteralPath $src)) {
            [System.Windows.Forms.MessageBox]::Show("有効なファイルまたはフォルダを選択してください。", "エラー") | Out-Null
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
        if (-not $chkTranscribe.Checked -and -not $chkAudio.Checked) {
            [System.Windows.Forms.MessageBox]::Show("「ローカル文字起こしを実行する (whisper.cpp)」か「音声ファイルも書き出す」のどちらかにチェックを入れてください。", "エラー") | Out-Null
            return
        }
        $threadsText = $txtThreads.Text.Trim()
        $threadsVal = 0
        if (-not [int]::TryParse($threadsText, [ref]$threadsVal) -or $threadsVal -lt 0) {
            [System.Windows.Forms.MessageBox]::Show("スレッド数は 0 以上の整数で入力してください（0 = 自動）。" + $nl + "入力値: $threadsText", "エラー") | Out-Null
            return
        }
        $ffText = $txtFf.Text.Trim().Trim('"')
        if (-not [TranscriberEngine]::FindFfmpeg($ffText, $scriptDir)) {
            [System.Windows.Forms.MessageBox]::Show("ffmpeg.exe が見つかりません。" + $nl + "ffmpeg をインストールして PATH を通すか、このスクリプトと同じフォルダに ffmpeg.exe を置くか、「ffmpeg.exe」欄で場所を指定してください。", "エラー") | Out-Null
            return
        }
        $whisperText = $txtWhisper.Text.Trim().Trim('"')
        $modelText = $txtModel.Text.Trim().Trim('"')
        if ($chkTranscribe.Checked) {
            if (-not [TranscriberTools]::FindWhisperCli($whisperText, $scriptDir)) {
                [System.Windows.Forms.MessageBox]::Show("whisper-cli.exe が見つかりません。" + $nl + "whisper.cpp の whisper-cli.exe を、このスクリプトと同じフォルダに置くか、「whisper-cli.exe」欄で場所を指定してください。", "エラー") | Out-Null
                return
            }
            if (-not [TranscriberTools]::FindWhisperModel($modelText, $scriptDir)) {
                [System.Windows.Forms.MessageBox]::Show("whisper のモデルファイル (.bin) が見つかりません。" + $nl + "ggml-*.bin をこのスクリプトと同じフォルダか models フォルダに置くか、「モデル (.bin)」欄で場所を指定してください。", "エラー") | Out-Null
                return
            }
        }
        $langText = $cmbLang.Text.Trim()
        if (-not $langText) { $langText = "ja" }
        try {
            Save-TranscriberConfig -Values @{
                InputPath         = $src
                OutDir            = $out
                IncludeSubfolders = [bool]$chkSub.Checked
                FfmpegPath        = $ffText
                WhisperCliPath    = $whisperText
                WhisperModelPath  = $modelText
                WhisperLanguage   = $langText
                WhisperThreads    = $threadsText
                Transcribe        = [bool]$chkTranscribe.Checked
                SaveSrt           = [bool]$chkSaveSrt.Checked
                ExportAudio       = [bool]$chkAudio.Checked
                AudioFormat       = [string]$cmbAudioFmt.SelectedItem
            }
        } catch {
            $lblStatus.Text = "設定ファイルを保存できませんでした: $($_.Exception.Message)"
        }

        $opt = New-Object TranscribeOptions
        $opt.FfmpegPath = $ffText
        $opt.IncludeSubfolders = [bool]$chkSub.Checked
        $opt.ExportAudio = [bool]$chkAudio.Checked
        $opt.AudioFormat = [string]$cmbAudioFmt.SelectedItem
        $opt.Transcribe = [bool]$chkTranscribe.Checked
        $opt.WhisperCliPath = $whisperText
        $opt.WhisperModelPath = $modelText
        $opt.Language = $langText
        $opt.Threads = [int]$threadsVal
        $opt.SaveSrt = [bool]$chkSaveSrt.Checked

        $btnRun.Enabled = $false
        $btnCancel.Enabled = $true
        $progressBar.Value = 0
        $lblStatus.Text = "準備中"
        [TranscriberTools]::ResetCancel()
        $job = New-Object TranscribeJob
        $script:TrJob = $job
        $job.Start($src, $out, $opt, $scriptDir)
        $timer.Start()
    }.GetNewClosure())

    $form.Add_FormClosing({
        if ($null -ne $script:TrJob -and -not $script:TrJob.Finished) {
            [TranscriberTools]::RequestCancel()
        }
    }.GetNewClosure())

    return $form
}

if (-not $NoGui) {
    $form = New-Mp4TranscriberForm
    [void]$form.ShowDialog()
}
