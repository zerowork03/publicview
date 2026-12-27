param(
    [string]$InputDir = "",
    [string]$OutputDir = "",
    [switch]$Overwrite,
    [switch]$CopyOtherFiles,
    [switch]$NoLogCsv,
    [switch]$Headless
)

# xls_to_xlsx.ps1
# .xls を .xlsx に変換し、元のフォルダ構成を保ったまま別フォルダへ保存します。
# Windows PowerShell 5.1 とデスクトップ版 Excel で動作します。

$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

try {
    [System.Windows.Forms.Application]::EnableVisualStyles()
} catch { }
$dpiCs = @"
using System;
using System.Runtime.InteropServices;
public static class XlsToXlsxDpi {
    [DllImport("user32.dll")]
    public static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
}
"@
try {
    Add-Type -TypeDefinition $dpiCs -Language CSharp
    [void][XlsToXlsxDpi]::SetProcessDPIAware()
} catch { }

$folderPickerCs = @"
using System;
using System.Runtime.InteropServices;

public class ModernFolderPickerXlsToXlsx {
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

$script:CancelRequested = $false
$script:UiPump = $null
$script:UiLog = $null
$script:UiProgress = $null
$script:UiStatus = $null
function Get-NormalizedFullPath {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return "" }
    $full = [System.IO.Path]::GetFullPath($Path.Trim().Trim('"'))
    if ($full.Length -gt 3) { $full = $full.TrimEnd('\') }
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
    $prefix = $Parent
    if (-not $prefix.EndsWith('\')) { $prefix = $prefix + '\' }
    return $Child.StartsWith($prefix, [System.StringComparison]::OrdinalIgnoreCase)
}

function Get-RelativePathFromRoot {
    param([string]$Root, [string]$FullPath)
    $rootFull = Get-NormalizedFullPath -Path $Root
    $target = [System.IO.Path]::GetFullPath($FullPath)
    if (Test-SamePath -A $target.TrimEnd('\') -B $rootFull) { return "" }
    $prefix = $rootFull
    if (-not $prefix.EndsWith('\')) { $prefix = $prefix + '\' }
    if ($target.StartsWith($prefix, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $target.Substring($prefix.Length)
    }
    return [System.IO.Path]::GetFileName($target)
}

function Test-IsXlsFile {
    param($File)
    if ($null -eq $File) { return $false }
    if ($File.Name.StartsWith('~$')) { return $false }
    return ($File.Extension -ieq '.xls')
}

function Test-IsLockFile {
    param($File)
    if ($null -eq $File) { return $false }
    return $File.Name.StartsWith('~$')
}

function ConvertTo-CsvField {
    param([string]$Value)
    if ($null -eq $Value) { $Value = "" }
    $cr = [string][char]13
    $lf = [string][char]10
    $needsQuote = $Value.Contains(',') -or $Value.Contains('"') -or $Value.Contains($cr) -or $Value.Contains($lf)
    $escaped = $Value.Replace('"', '""')
    if ($needsQuote) { return '"' + $escaped + '"' }
    return $escaped
}

function Write-XlsLogLine {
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

function Update-XlsProgress {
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
}

function New-LogRow {
    param(
        [string]$RelativePath,
        [string]$SourcePath,
        [string]$DestPath,
        [string]$Kind,
        [string]$Result,
        [string]$Detail
    )
    return [pscustomobject]@{
        RelativePath = $RelativePath
        SourcePath   = $SourcePath
        DestPath     = $DestPath
        Kind         = $Kind
        Result       = $Result
        Detail       = $Detail
    }
}

function Save-XlsLogCsv {
    param([string]$LogPath, $Rows)
    $lines = New-Object System.Collections.Generic.List[string]
    $header = @('相対パス', '元ファイル', '出力ファイル', '種別', '結果', '詳細') | ForEach-Object { ConvertTo-CsvField $_ }
    $lines.Add(($header -join ','))
    foreach ($row in $Rows) {
        $fields = @(
            (ConvertTo-CsvField ([string]$row.RelativePath)),
            (ConvertTo-CsvField ([string]$row.SourcePath)),
            (ConvertTo-CsvField ([string]$row.DestPath)),
            (ConvertTo-CsvField ([string]$row.Kind)),
            (ConvertTo-CsvField ([string]$row.Result)),
            (ConvertTo-CsvField ([string]$row.Detail))
        )
        $lines.Add(($fields -join ','))
    }
    $utf8bom = New-Object System.Text.UTF8Encoding $true
    $writer = New-Object System.IO.StreamWriter($LogPath, $false, $utf8bom)
    try {
        foreach ($line in $lines) {
            $writer.WriteLine([string]$line)
        }
    } finally {
        $writer.Close()
    }
}

function Get-ExcelProcessIds {
    return @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object { [int]$_.Id })
}

function Get-ExcelPidFromApp {
    param($ExcelApp)
    try {
        $hwnd = [IntPtr]$ExcelApp.Hwnd
        $procId = [uint32]0
        [void][XlsToXlsxDpi]::GetWindowThreadProcessId($hwnd, [ref]$procId)
        return [int]$procId
    } catch {
        return 0
    }
}

function Release-ComSafe {
    param($ComObject)
    if ($null -eq $ComObject) { return }
    try {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ComObject)
    } catch { }
}

function Test-PasswordError {
    param([string]$Message)
    if ([string]::IsNullOrEmpty($Message)) { return $false }
    $m = $Message.ToLowerInvariant()
    if ($m.Contains('password')) { return $true }
    if ($Message.Contains('パスワード')) { return $true }
    return $false
}

function Get-SuggestedOutputDir {
    param([string]$InputPath)
    if ([string]::IsNullOrWhiteSpace($InputPath)) { return "" }
    try {
        $full = Get-NormalizedFullPath -Path $InputPath
        $parent = [System.IO.Path]::GetDirectoryName($full)
        $name = [System.IO.Path]::GetFileName($full)
        if ([string]::IsNullOrEmpty($parent) -or [string]::IsNullOrEmpty($name)) { return ($full + "_xlsx") }
        return (Join-Path $parent ($name + "_xlsx"))
    } catch {
        return ""
    }
}

function Get-DestDirForRelative {
    param([string]$OutputFull, [string]$RelativeFile)
    $relDir = [System.IO.Path]::GetDirectoryName($RelativeFile)
    if ([string]::IsNullOrEmpty($relDir)) { return $OutputFull }
    return (Join-Path $OutputFull $relDir)
}

function Test-ConversionPaths {
    param([string]$InDir, [string]$OutDir)
    $result = [pscustomobject]@{
        Ok = $false
        Message = ""
        InputFull = ""
        OutputFull = ""
        ExcludeOutputSubtree = $false
    }
    if ([string]::IsNullOrWhiteSpace($InDir)) {
        $result.Message = "入力フォルダを指定してください。"
        return $result
    }
    if ([string]::IsNullOrWhiteSpace($OutDir)) {
        $result.Message = "出力フォルダを指定してください。"
        return $result
    }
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
        $result.Message = "出力フォルダは入力フォルダとは別のフォルダを指定してください。同じフォルダには保存しません。"
        return $result
    }
    if (Test-Path -LiteralPath $outFull -PathType Leaf) {
        $result.Message = "出力先に同名のファイルがあるため、フォルダとして使えません: $outFull"
        return $result
    }
    $result.Ok = $true
    $result.InputFull = $inFull
    $result.OutputFull = $outFull
    $result.ExcludeOutputSubtree = (Test-PathIsInside -Child $outFull -Parent $inFull) -and -not (Test-SamePath -A $outFull -B $inFull)
    if ($result.ExcludeOutputSubtree) {
        $result.Message = "出力フォルダが入力フォルダの中にあるため、出力フォルダ配下は走査しません。"
    }
    return $result
}

function Get-ScanFiles {
    param([string]$InputFull, [string]$OutputFull, [bool]$ExcludeOutputSubtree)
    $all = @(Get-ChildItem -LiteralPath $InputFull -Recurse -File -Force -ErrorAction SilentlyContinue)
    $kept = New-Object System.Collections.Generic.List[object]
    foreach ($f in $all) {
        if (Test-IsLockFile -File $f) { continue }
        if ($ExcludeOutputSubtree) {
            $dirFull = Get-NormalizedFullPath -Path $f.DirectoryName
            if (Test-PathIsInside -Child $dirFull -Parent $OutputFull) { continue }
        }
        $kept.Add($f)
    }
    return $kept
}
function Invoke-XlsToXlsxConversion {
    param(
        [string]$InDir,
        [string]$OutDir,
        [bool]$DoOverwrite,
        [bool]$DoCopyOther,
        [bool]$WriteLog
    )

    $script:CancelRequested = $false
    $summary = [ordered]@{
        Ok = $false
        ExitCode = 1
        Message = ""
        Converted = 0
        Skipped = 0
        Errors = 0
        Copied = 0
        CopySkipped = 0
        CopyErrors = 0
        Cancelled = $false
        LogPath = ""
        LingeringExcel = 0
        Rows = @()
    }

    $check = Test-ConversionPaths -InDir $InDir -OutDir $OutDir
    if (-not $check.Ok) {
        $summary.Message = $check.Message
        Write-XlsLogLine $check.Message
        return [pscustomobject]$summary
    }
    if ($check.ExcludeOutputSubtree) {
        Write-XlsLogLine $check.Message
    }

    $inputFull = $check.InputFull
    $outputFull = $check.OutputFull
    if (-not (Test-Path -LiteralPath $outputFull -PathType Container)) {
        New-Item -ItemType Directory -Path $outputFull -Force | Out-Null
    }

    $files = @(Get-ScanFiles -InputFull $inputFull -OutputFull $outputFull -ExcludeOutputSubtree $check.ExcludeOutputSubtree)
    $xlsFiles = @($files | Where-Object { Test-IsXlsFile -File $_ } | Sort-Object FullName)
    $otherFiles = @()
    if ($DoCopyOther) {
        $otherFiles = @($files | Where-Object { -not (Test-IsXlsFile -File $_) } | Sort-Object FullName)
    }

    $rows = New-Object System.Collections.Generic.List[object]
    $xlsDestKeys = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($xf in $xlsFiles) {
        $rel = Get-RelativePathFromRoot -Root $inputFull -FullPath $xf.FullName
        $destDir = Get-DestDirForRelative -OutputFull $outputFull -RelativeFile $rel
        $destPath = Join-Path $destDir ($xf.BaseName + '.xlsx')
        [void]$xlsDestKeys.Add([System.IO.Path]::GetFullPath($destPath))
    }

    $total = $xlsFiles.Count + $otherFiles.Count
    $done = 0
    Update-XlsProgress -Done 0 -Total $total -Status ("対象 .xls: {0} 件" -f $xlsFiles.Count)

    $excel = $null
    $excelPid = 0
    $pidsBefore = @(Get-ExcelProcessIds)
    $needExcel = $false
    foreach ($xf in $xlsFiles) {
        $rel = Get-RelativePathFromRoot -Root $inputFull -FullPath $xf.FullName
        $destDir = Get-DestDirForRelative -OutputFull $outputFull -RelativeFile $rel
        $destPath = Join-Path $destDir ($xf.BaseName + '.xlsx')
        if ($DoOverwrite -or -not (Test-Path -LiteralPath $destPath)) {
            $needExcel = $true
            break
        }
    }

    $excelFailed = $false
    try {
        if ($needExcel) {
            try {
                $excel = New-Object -ComObject Excel.Application
                $excel.Visible = $false
                $excel.DisplayAlerts = $false
                $excel.ScreenUpdating = $false
                $excel.EnableEvents = $false
                $excel.AskToUpdateLinks = $false
                $excel.AutomationSecurity = 3
                $excelPid = Get-ExcelPidFromApp -ExcelApp $excel
                if ($excelPid -le 0) {
                    $pidsAfter = @(Get-ExcelProcessIds)
                    $newPids = @($pidsAfter | Where-Object { $pidsBefore -notcontains $_ })
                    if ($newPids.Count -eq 1) { $excelPid = [int]$newPids[0] }
                }
            } catch {
                $excelFailed = $true
                $summary.Message = "Excel を起動できませんでした。デスクトップ版の Excel が必要です: $($_.Exception.Message)"
                Write-XlsLogLine $summary.Message
                $excel = $null
            }
        }

        foreach ($xf in $xlsFiles) {
            if ($script:CancelRequested) {
                $summary.Cancelled = $true
                break
            }
            $rel = Get-RelativePathFromRoot -Root $inputFull -FullPath $xf.FullName
            $destDir = Get-DestDirForRelative -OutputFull $outputFull -RelativeFile $rel
            $destPath = Join-Path $destDir ($xf.BaseName + '.xlsx')

            if ((-not $DoOverwrite) -and (Test-Path -LiteralPath $destPath)) {
                $summary.Skipped++
                $detail = "出力先に同名の .xlsx があるためスキップしました（上書きなし）。"
                $rows.Add((New-LogRow -RelativePath $rel -SourcePath $xf.FullName -DestPath $destPath -Kind "xls変換" -Result "スキップ" -Detail $detail))
                Write-XlsLogLine ("SKIP  {0}" -f $rel)
                $done++
                Update-XlsProgress -Done $done -Total $total -Status ("処理中 {0}/{1}  変換 {2}  スキップ {3}  エラー {4}" -f $done, $total, $summary.Converted, $summary.Skipped, $summary.Errors)
                continue
            }

            if ($null -eq $excel) {
                $summary.Errors++
                $detail = "Excel を起動できませんでした。"
                if ($excelFailed -and $summary.Message) { $detail = $summary.Message }
                $rows.Add((New-LogRow -RelativePath $rel -SourcePath $xf.FullName -DestPath $destPath -Kind "xls変換" -Result "エラー" -Detail $detail))
                Write-XlsLogLine ("ERROR {0}  {1}" -f $rel, $detail)
                $done++
                continue
            }

            $wb = $null
            try {
                if (-not (Test-Path -LiteralPath $destDir -PathType Container)) {
                    New-Item -ItemType Directory -Path $destDir -Force | Out-Null
                }
                if ($DoOverwrite -and (Test-Path -LiteralPath $destPath)) {
                    Remove-Item -LiteralPath $destPath -Force
                }
                # 第5引数 Password に空文字を渡し、パスワード入力ダイアログで止まらないようにする
                $wb = $excel.Workbooks.Open($xf.FullName, 0, $true, [Type]::Missing, "")
                $wb.SaveAs($destPath, 51)
                $summary.Converted++
                $rows.Add((New-LogRow -RelativePath $rel -SourcePath $xf.FullName -DestPath $destPath -Kind "xls変換" -Result "成功" -Detail "xlsx として保存しました。"))
                Write-XlsLogLine ("OK    {0}" -f $rel)
            } catch {
                $msg = $_.Exception.Message
                if (Test-PasswordError -Message $msg) {
                    $summary.Skipped++
                    $rows.Add((New-LogRow -RelativePath $rel -SourcePath $xf.FullName -DestPath $destPath -Kind "xls変換" -Result "スキップ" -Detail ("パスワード付きのためスキップしました: " + $msg)))
                    Write-XlsLogLine ("SKIP  {0}  (パスワード付き)" -f $rel)
                } else {
                    $summary.Errors++
                    $rows.Add((New-LogRow -RelativePath $rel -SourcePath $xf.FullName -DestPath $destPath -Kind "xls変換" -Result "エラー" -Detail $msg))
                    Write-XlsLogLine ("ERROR {0}  {1}" -f $rel, $msg)
                }
            } finally {
                if ($null -ne $wb) {
                    try { $wb.Close($false) } catch { }
                    Release-ComSafe -ComObject $wb
                    $wb = $null
                }
            }

            $done++
            Update-XlsProgress -Done $done -Total $total -Status ("処理中 {0}/{1}  変換 {2}  スキップ {3}  エラー {4}" -f $done, $total, $summary.Converted, $summary.Skipped, $summary.Errors)
        }

        if ((-not $summary.Cancelled) -and $DoCopyOther) {
            foreach ($of in $otherFiles) {
                if ($script:CancelRequested) {
                    $summary.Cancelled = $true
                    break
                }
                $rel = Get-RelativePathFromRoot -Root $inputFull -FullPath $of.FullName
                $destDir = Get-DestDirForRelative -OutputFull $outputFull -RelativeFile $rel
                $destPath = Join-Path $destDir $of.Name
                $destFull = [System.IO.Path]::GetFullPath($destPath)

                if ($xlsDestKeys.Contains($destFull)) {
                    $summary.CopySkipped++
                    $detail = "同じフォルダの .xls を変換した .xlsx を優先するため、元の同名ファイルはコピーしません。"
                    $rows.Add((New-LogRow -RelativePath $rel -SourcePath $of.FullName -DestPath $destPath -Kind "コピー" -Result "スキップ" -Detail $detail))
                    Write-XlsLogLine ("SKIP  コピー {0}  (.xls 変換結果を優先)" -f $rel)
                    $done++
                    Update-XlsProgress -Done $done -Total $total -Status ("処理中 {0}/{1}" -f $done, $total)
                    continue
                }

                if ((-not $DoOverwrite) -and (Test-Path -LiteralPath $destPath)) {
                    $summary.CopySkipped++
                    $rows.Add((New-LogRow -RelativePath $rel -SourcePath $of.FullName -DestPath $destPath -Kind "コピー" -Result "スキップ" -Detail "出力先に同名ファイルがあるためスキップしました（上書きなし）。"))
                    Write-XlsLogLine ("SKIP  コピー {0}" -f $rel)
                    $done++
                    Update-XlsProgress -Done $done -Total $total -Status ("処理中 {0}/{1}" -f $done, $total)
                    continue
                }

                try {
                    if (-not (Test-Path -LiteralPath $destDir -PathType Container)) {
                        New-Item -ItemType Directory -Path $destDir -Force | Out-Null
                    }
                    if ($DoOverwrite) {
                        Copy-Item -LiteralPath $of.FullName -Destination $destPath -Force
                    } else {
                        Copy-Item -LiteralPath $of.FullName -Destination $destPath
                    }
                    $summary.Copied++
                    $rows.Add((New-LogRow -RelativePath $rel -SourcePath $of.FullName -DestPath $destPath -Kind "コピー" -Result "成功" -Detail "同じフォルダ構成でコピーしました。"))
                    Write-XlsLogLine ("COPY  {0}" -f $rel)
                } catch {
                    $summary.CopyErrors++
                    $rows.Add((New-LogRow -RelativePath $rel -SourcePath $of.FullName -DestPath $destPath -Kind "コピー" -Result "エラー" -Detail $_.Exception.Message))
                    Write-XlsLogLine ("ERROR コピー {0}  {1}" -f $rel, $_.Exception.Message)
                }
                $done++
                Update-XlsProgress -Done $done -Total $total -Status ("処理中 {0}/{1}  変換 {2}  スキップ {3}  エラー {4}" -f $done, $total, $summary.Converted, $summary.Skipped, $summary.Errors)
            }
        }
    } finally {
        if ($null -ne $excel) {
            try { $excel.Quit() } catch { }
            Release-ComSafe -ComObject $excel
            $excel = $null
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        if ($excelPid -gt 0) {
            $still = Get-Process -Id $excelPid -ErrorAction SilentlyContinue
            if ($null -ne $still) {
                Start-Sleep -Milliseconds 800
                $still = Get-Process -Id $excelPid -ErrorAction SilentlyContinue
            }
            if ($null -ne $still -and $still.ProcessName -eq 'EXCEL') {
                try { Stop-Process -Id $excelPid -Force -ErrorAction SilentlyContinue } catch { }
                Start-Sleep -Milliseconds 300
            }
            if ($null -ne (Get-Process -Id $excelPid -ErrorAction SilentlyContinue)) {
                $summary.LingeringExcel = 1
            }
        }
    }

    if ($WriteLog -and (Test-Path -LiteralPath $outputFull -PathType Container)) {
        try {
            $logPath = Join-Path $outputFull 'xls_to_xlsx_log.csv'
            Save-XlsLogCsv -LogPath $logPath -Rows $rows
            $summary.LogPath = $logPath
            Write-XlsLogLine ("ログ: {0}" -f $logPath)
        } catch {
            Write-XlsLogLine ("ログを保存できませんでした: {0}" -f $_.Exception.Message)
        }
    }

    $summary.Rows = @($rows.ToArray())
    $fail = $summary.Errors + $summary.CopyErrors
    if ($summary.Cancelled) {
        $summary.Ok = $false
        $summary.ExitCode = 1
        $summary.Message = "中止しました。"
    } elseif ($fail -gt 0) {
        $summary.Ok = $false
        $summary.ExitCode = 1
        if ([string]::IsNullOrEmpty($summary.Message)) { $summary.Message = "エラーがありました。" }
    } else {
        $summary.Ok = $true
        $summary.ExitCode = 0
        if ([string]::IsNullOrEmpty($summary.Message)) { $summary.Message = "完了しました。" }
    }
    return [pscustomobject]$summary
}

function Write-XlsSummary {
    param($Summary, [string]$InDir, [string]$OutDir)
    Write-Output "===== xls_to_xlsx 結果 ====="
    Write-Output ("入力フォルダ: {0}" -f $InDir)
    Write-Output ("出力フォルダ: {0}" -f $OutDir)
    Write-Output ("変換成功: {0}" -f $Summary.Converted)
    Write-Output ("スキップ: {0}" -f $Summary.Skipped)
    Write-Output ("エラー: {0}" -f $Summary.Errors)
    Write-Output ("コピー成功: {0}" -f $Summary.Copied)
    Write-Output ("コピースキップ: {0}" -f $Summary.CopySkipped)
    Write-Output ("コピーエラー: {0}" -f $Summary.CopyErrors)
    Write-Output ("中止: {0}" -f $Summary.Cancelled)
    if ($Summary.LogPath) { Write-Output ("ログCSV: {0}" -f $Summary.LogPath) }
    Write-Output ("メッセージ: {0}" -f $Summary.Message)
    Write-Output ("終了コード: {0}" -f $Summary.ExitCode)
}
function New-XlsLabel {
    param([string]$Text, [int]$X, [int]$Y, [int]$W, [int]$H = 22)
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $Text
    $l.Location = New-Object System.Drawing.Point($X, $Y)
    $l.Size = New-Object System.Drawing.Size($W, $H)
    $l.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    return $l
}

function New-XlsButton {
    param([string]$Text, [int]$X, [int]$Y, [int]$W, [int]$H = 28)
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text
    $b.Location = New-Object System.Drawing.Point($X, $Y)
    $b.Size = New-Object System.Drawing.Size($W, $H)
    return $b
}

function New-XlsToXlsxForm {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = "xls を xlsx に変換（フォルダ構成を保って別フォルダへ保存）"
    $form.Font = New-Object System.Drawing.Font("Yu Gothic UI", 9)
    $form.StartPosition = "CenterScreen"
    $form.FormBorderStyle = "FixedDialog"
    $form.MaximizeBox = $false
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::None
    $form.ClientSize = New-Object System.Drawing.Size(740, 600)

    $form.Controls.Add((New-XlsLabel -Text "入力フォルダ:" -X 16 -Y 16 -W 110))
    $txtIn = New-Object System.Windows.Forms.TextBox
    $txtIn.Name = "txtIn"
    $txtIn.Location = New-Object System.Drawing.Point(130, 16)
    $txtIn.Size = New-Object System.Drawing.Size(490, 24)
    if (-not [string]::IsNullOrWhiteSpace($InputDir)) { $txtIn.Text = $InputDir }
    $form.Controls.Add($txtIn)

    $btnIn = New-XlsButton -Text "参照..." -X 630 -Y 14 -W 94
    $btnIn.Name = "btnIn"
    $form.Controls.Add($btnIn)

    $form.Controls.Add((New-XlsLabel -Text "出力フォルダ:" -X 16 -Y 50 -W 110))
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

    $btnOut = New-XlsButton -Text "参照..." -X 630 -Y 48 -W 94
    $btnOut.Name = "btnOut"
    $form.Controls.Add($btnOut)

    $chkOverwrite = New-Object System.Windows.Forms.CheckBox
    $chkOverwrite.Name = "chkOverwrite"
    $chkOverwrite.Text = "出力先に同名の .xlsx がある場合は上書きする"
    $chkOverwrite.Location = New-Object System.Drawing.Point(130, 86)
    $chkOverwrite.Size = New-Object System.Drawing.Size(560, 24)
    $chkOverwrite.Checked = [bool]$Overwrite
    $form.Controls.Add($chkOverwrite)

    $chkCopy = New-Object System.Windows.Forms.CheckBox
    $chkCopy.Name = "chkCopy"
    $chkCopy.Text = ".xls 以外のファイル（.xlsx など）も同じフォルダ構成でコピーする"
    $chkCopy.Location = New-Object System.Drawing.Point(130, 114)
    $chkCopy.Size = New-Object System.Drawing.Size(580, 24)
    $chkCopy.Checked = [bool]$CopyOtherFiles
    $form.Controls.Add($chkCopy)

    $chkLog = New-Object System.Windows.Forms.CheckBox
    $chkLog.Name = "chkLog"
    $chkLog.Text = "変換結果ログ（xls_to_xlsx_log.csv）を出力フォルダに保存する"
    $chkLog.Location = New-Object System.Drawing.Point(130, 142)
    $chkLog.Size = New-Object System.Drawing.Size(580, 24)
    $chkLog.Checked = -not [bool]$NoLogCsv
    $form.Controls.Add($chkLog)

    $lblNote = New-Object System.Windows.Forms.Label
    $lblNote.Name = "lblNote"
    $lblNote.Text = "※ マクロ付き .xls はマクロを除いた .xlsx として保存されます。パスワード付きファイルはスキップしてログに記録します。"
    $lblNote.Location = New-Object System.Drawing.Point(16, 174)
    $lblNote.Size = New-Object System.Drawing.Size(708, 36)
    $form.Controls.Add($lblNote)

    $btnStart = New-XlsButton -Text "変換開始" -X 16 -Y 218 -W 120 -H 32
    $btnStart.Name = "btnStart"
    $btnCancel = New-XlsButton -Text "中止" -X 146 -Y 218 -W 100 -H 32
    $btnCancel.Name = "btnCancel"
    $btnCancel.Enabled = $false
    $btnOpen = New-XlsButton -Text "出力フォルダを開く" -X 256 -Y 218 -W 160 -H 32
    $btnOpen.Name = "btnOpen"
    $form.Controls.Add($btnStart)
    $form.Controls.Add($btnCancel)
    $form.Controls.Add($btnOpen)

    $progress = New-Object System.Windows.Forms.ProgressBar
    $progress.Name = "progress"
    $progress.Location = New-Object System.Drawing.Point(16, 262)
    $progress.Size = New-Object System.Drawing.Size(708, 22)
    $progress.Minimum = 0
    $progress.Maximum = 100
    $form.Controls.Add($progress)

    $lblStatus = New-XlsLabel -Text "待機中" -X 16 -Y 290 -W 708 -H 22
    $lblStatus.Name = "lblStatus"
    $form.Controls.Add($lblStatus)

    $txtLog = New-Object System.Windows.Forms.TextBox
    $txtLog.Name = "txtLog"
    $txtLog.Location = New-Object System.Drawing.Point(16, 318)
    $txtLog.Size = New-Object System.Drawing.Size(708, 264)
    $txtLog.Multiline = $true
    $txtLog.ScrollBars = "Vertical"
    $txtLog.ReadOnly = $true
    $txtLog.BackColor = [System.Drawing.Color]::White
    $form.Controls.Add($txtLog)

    $btnIn.Add_Click({
        $selected = [ModernFolderPickerXlsToXlsx]::ShowDialog("入力フォルダを選択してください", $txtIn.Text.Trim())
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
        $selected = [ModernFolderPickerXlsToXlsx]::ShowDialog("出力フォルダを選択してください", $initial)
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
            [void][System.Windows.Forms.MessageBox]::Show("出力フォルダがまだありません。", "xls を xlsx に変換", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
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
        $check = Test-ConversionPaths -InDir $inPath -OutDir $outPath
        if (-not $check.Ok) {
            [void][System.Windows.Forms.MessageBox]::Show($check.Message, "xls を xlsx に変換", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }
        if ($check.ExcludeOutputSubtree) {
            $nl = [Environment]::NewLine
            $ans = [System.Windows.Forms.MessageBox]::Show(($check.Message + $nl + "このまま続けますか？"), "xls を xlsx に変換", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Warning)
            if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) { return }
        }

        $txtLog.Clear()
        $progress.Value = 0
        $btnStart.Enabled = $false
        $btnCancel.Enabled = $true
        $script:CancelRequested = $false
        $script:UiLog = $txtLog
        $script:UiProgress = $progress
        $script:UiStatus = $lblStatus
        $script:UiPump = { [System.Windows.Forms.Application]::DoEvents() }
        try {
            $sum = Invoke-XlsToXlsxConversion -InDir $inPath -OutDir $outPath -DoOverwrite ([bool]$chkOverwrite.Checked) -DoCopyOther ([bool]$chkCopy.Checked) -WriteLog ([bool]$chkLog.Checked)
            $lblStatus.Text = ("{0}  変換 {1} / スキップ {2} / エラー {3} / コピー {4}" -f $sum.Message, $sum.Converted, $sum.Skipped, $sum.Errors, $sum.Copied)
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
    })

    return $form
}

if ($Headless) {
    $sum = Invoke-XlsToXlsxConversion -InDir $InputDir -OutDir $OutputDir -DoOverwrite ([bool]$Overwrite) -DoCopyOther ([bool]$CopyOtherFiles) -WriteLog (-not [bool]$NoLogCsv)
    Write-XlsSummary -Summary $sum -InDir $InputDir -OutDir $OutputDir
    exit $sum.ExitCode
}

$form = New-XlsToXlsxForm
[void]$form.ShowDialog()
