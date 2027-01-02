param(
    [switch]$NoGui,
    [string]$OutFile = "",
    [ValidateRange(100, 3600000)]
    [int]$IntervalMs = 500,
    [switch]$NoStart,
    [switch]$NoTimestamp,
    [ValidateRange(1, 3600)]
    [int]$SettleSeconds = 3
)

# live_captions_logger.ps1
# Windows 11 のライブキャプションの字幕を、テキストファイルに追記し続けます。
# Windows PowerShell 5.1 で動作します。

$ErrorActionPreference = "Stop"

$script:LcBaseDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).ProviderPath }
$script:LcConfigPath = Join-Path $script:LcBaseDir "live_captions_logger.config.json"
$script:LcDefaultDir = Join-Path $script:LcBaseDir "captions"
$script:LcUtf8 = New-Object System.Text.UTF8Encoding($false)
$script:LcCulture = [System.Globalization.CultureInfo]::InvariantCulture
$script:LcConfigLoadWarning = $null
$script:LcSession = $null
$script:LcOnLine = $null
$script:LcOnNotice = $null
$script:LcUi = @{}
$script:LcLastHeaderDate = ""

# ---- 純粋ロジック ----

function Split-CaptionText {
    param([AllowNull()][AllowEmptyString()][string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return }
    $parts = [regex]::Split($Text, "\r\n|[\r\n\u0085\u2028\u2029]")
    foreach ($part in $parts) {
        $line = $part.Trim()
        if ($line.Length -gt 0) { $line }
    }
}

function Get-CaptionOverlap {
    param(
        [AllowNull()][AllowEmptyCollection()][string[]]$Written = @(),
        [AllowNull()][AllowEmptyCollection()][string[]]$Current = @()
    )
    [string[]]$old = @()
    if ($null -ne $Written) { $old = $Written }
    [string[]]$cur = @()
    if ($null -ne $Current) { $cur = $Current }
    $max = [Math]::Min($old.Count, $cur.Count)
    for ($j = $max; $j -ge 1; $j--) {
        $same = $true
        $offset = $old.Count - $j
        for ($i = 0; $i -lt $j; $i++) {
            if (-not [string]::Equals([string]$old[$offset + $i], [string]$cur[$i], [System.StringComparison]::Ordinal)) {
                $same = $false
                break
            }
        }
        if ($same) { return $j }
    }
    return 0
}

function Get-CaptionNewLines {
    param(
        [AllowNull()][AllowEmptyCollection()][string[]]$Written = @(),
        [AllowNull()][AllowEmptyCollection()][string[]]$Current = @()
    )
    [string[]]$cur = @()
    if ($null -ne $Current) { $cur = $Current }
    if ($cur.Count -eq 0) { return }
    $j = Get-CaptionOverlap -Written $Written -Current $cur
    if ($j -lt $cur.Count) {
        $cur[$j..($cur.Count - 1)]
    }
}

function New-CaptionState {
    return @{
        History = (New-Object 'System.Collections.Generic.List[string]')
        Pending = ""
        Count   = 0
        Closed  = $false
        Initialized = $false
        PendingTime = $null
        ChangedTime = $null
        TailSaved = $false
        TailBaseline = ""
        LastScreen = [string[]]@()
    }
}

function Get-CaptionUpdate {
    param($State, [AllowNull()][AllowEmptyString()][string]$Text)
    $lines = @(Split-CaptionText -Text $Text)
    if ($lines.Count -eq 0) {
        # 一時的に空になっても、最後に読めた未確定行は残します。
        return @{ Lines = [string[]]@(); Pending = [string]$State.Pending }
    }
    [string[]]$confirmed = @()
    if ($lines.Count -gt 1) { $confirmed = $lines[0..($lines.Count - 2)] }
    [string[]]$newLines = @(Get-CaptionNewLines -Written ([string[]]$State.History.ToArray()) -Current $confirmed)
    return @{
        Lines   = $newLines
        Pending = [string]$lines[$lines.Count - 1]
    }
}

function Add-CaptionHistory {
    param($State, [AllowNull()][AllowEmptyCollection()][string[]]$Lines = @())
    foreach ($line in $Lines) {
        if ($null -eq $line -or $line -eq "") { continue }
        $State.History.Add([string]$line)
        $State.Count++
    }
    while ($State.History.Count -gt 100) {
        $State.History.RemoveAt(0)
    }
}

function Get-CaptionFinalLines {
    param($State)
    if ($State.Closed) { return }
    $pending = [string]$State.Pending
    if ([string]::IsNullOrEmpty($pending)) { return }
    if ($State.History.Count -gt 0) {
        $last = [string]$State.History[$State.History.Count - 1]
        if ([string]::Equals($pending, $last, [System.StringComparison]::Ordinal)) { return }
    }
    $pending
}

# ---- パス・設定・ファイル ----

function Resolve-CaptionPath {
    param([string]$Path, [string]$BaseDir = $script:LcBaseDir)
    $p = [Environment]::ExpandEnvironmentVariables(([string]$Path).Trim().Trim('"'))
    if ([string]::IsNullOrWhiteSpace($p)) { throw "パスが空です。" }
    if (-not [System.IO.Path]::IsPathRooted($p)) {
        $p = Join-Path $BaseDir $p
    }
    return [System.IO.Path]::GetFullPath($p)
}

function Load-LiveCaptionsConfig {
    $script:LcConfigLoadWarning = $null
    if (Test-Path -LiteralPath $script:LcConfigPath) {
        try {
            $jsonText = [System.IO.File]::ReadAllText($script:LcConfigPath, [System.Text.Encoding]::UTF8)
            return $jsonText | ConvertFrom-Json
        } catch {
            $script:LcConfigLoadWarning = "設定ファイルを読み込めなかったため、初期値を使います: $($script:LcConfigPath) ($($_.Exception.Message))"
            return $null
        }
    }
    return $null
}

function Get-CfgValue {
    param($Cfg, [string]$Name, $Default)
    if ($null -ne $Cfg -and $null -ne $Cfg.PSObject.Properties[$Name] -and $null -ne $Cfg.$Name) {
        return $Cfg.$Name
    }
    return $Default
}

function Save-LiveCaptionsConfig {
    param([hashtable]$Values)
    $obj = [PSCustomObject]$Values
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    $json = $obj | ConvertTo-Json -Depth 2
    [System.IO.File]::WriteAllText($script:LcConfigPath, $json, $utf8NoBom)
}

function Get-SavedCaptionOutputDir {
    $cfg = Load-LiveCaptionsConfig
    $dir = [string](Get-CfgValue -Cfg $cfg -Name "OutputDir" -Default "")
    if ([string]::IsNullOrWhiteSpace($dir)) { return $script:LcDefaultDir }
    return (Resolve-CaptionPath -Path $dir)
}

function Get-SavedCaptionTimestamp {
    $cfg = Load-LiveCaptionsConfig
    $value = Get-CfgValue -Cfg $cfg -Name "Timestamp" -Default $true
    if ($value -is [bool]) { return [bool]$value }
    return $true
}

function Get-CaptionNow {
    return (Get-Date)
}

function Get-SavedCaptionSettleSeconds {
    $cfg = Load-LiveCaptionsConfig
    $value = 0
    if ([int]::TryParse([string](Get-CfgValue -Cfg $cfg -Name "SettleSeconds" -Default 3), [ref]$value)) {
        if ($value -ge 1 -and $value -le 3600) { return $value }
    }
    return 3
}

function Get-CaptionTimeText {
    return (Get-CaptionNow).ToString("yyyy-MM-dd HH:mm:ss", $script:LcCulture)
}

function Add-CaptionFileText {
    param([string]$Path, [string]$Text)
    $bytes = $script:LcUtf8.GetBytes($Text)
    $share = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
    $fs = New-Object System.IO.FileStream($Path, [System.IO.FileMode]::Append, [System.IO.FileAccess]::Write, $share)
    try {
        $fs.Write($bytes, 0, $bytes.Length)
        $fs.Flush($true)
    } finally {
        $fs.Dispose()
    }
}

function New-CaptionFile {
    param([string]$OutputDir = $script:LcDefaultDir, [string]$ExplicitFile = "")

    $crlf = [string][char]13 + [string][char]10
    $started = Get-CaptionNow
    $script:LcLastHeaderDate = $started.ToString("yyyy-MM-dd", $script:LcCulture)
    $header = "# ライブキャプション記録 開始 " + $started.ToString("yyyy-MM-dd HH:mm:ss", $script:LcCulture) + $crlf
    $share = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete

    if (-not [string]::IsNullOrWhiteSpace($ExplicitFile)) {
        $path = Resolve-CaptionPath -Path $ExplicitFile -BaseDir (Get-Location).ProviderPath
        if ($PSCommandPath -and [string]::Equals($path, [System.IO.Path]::GetFullPath($PSCommandPath), [System.StringComparison]::OrdinalIgnoreCase)) {
            throw "スクリプト自身は出力先に指定できません。"
        }
        if (Test-Path -LiteralPath $path -PathType Container) {
            throw "出力先にフォルダが指定されています: $path"
        }
        $dir = [System.IO.Path]::GetDirectoryName($path)
        [void][System.IO.Directory]::CreateDirectory($dir)
        $prefix = ""
        if ([System.IO.File]::Exists($path)) {
            $read = New-Object System.IO.FileStream($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, $share)
            try {
                if ($read.Length -gt 0) {
                    [void]$read.Seek(-1, [System.IO.SeekOrigin]::End)
                    $lastByte = $read.ReadByte()
                    if ($lastByte -ne 10) { $prefix = $crlf }
                }
            } finally {
                $read.Dispose()
            }
        }
        Add-CaptionFileText -Path $path -Text ($prefix + $header)
        return $path
    }

    if ([string]::IsNullOrWhiteSpace($OutputDir)) { $OutputDir = $script:LcDefaultDir }
    $dir = Resolve-CaptionPath -Path $OutputDir
    [void][System.IO.Directory]::CreateDirectory($dir)
    $stamp = (Get-Date).ToString("yyyyMMdd_HHmmss", $script:LcCulture)
    $suffix = 1
    while ($true) {
        if ($suffix -eq 1) { $name = "captions_" + $stamp + ".txt" }
        else { $name = "captions_" + $stamp + "_" + $suffix + ".txt" }
        $path = Join-Path $dir $name
        if ([System.IO.File]::Exists($path) -or [System.IO.Directory]::Exists($path)) {
            $suffix++
            continue
        }
        try {
            $fs = New-Object System.IO.FileStream($path, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write, $share)
        } catch {
            if ([System.IO.File]::Exists($path)) {
                $suffix++
                continue
            }
            throw
        }
        try {
            $bytes = $script:LcUtf8.GetBytes($header)
            $fs.Write($bytes, 0, $bytes.Length)
            $fs.Flush($true)
        } finally {
            $fs.Dispose()
        }
        return $path
    }
}

function Write-CaptionEntries {
    param($Session, [object[]]$Entries = @(), [switch]$BeforeStart)
    if ($null -eq $Entries -or $Entries.Count -eq 0) { return }
    $crlf = [string][char]13 + [string][char]10
    $useTimestamp = $true
    if ($Session.ContainsKey("Timestamp")) { $useTimestamp = [bool]$Session["Timestamp"] }
    $output = New-Object 'System.Collections.Generic.List[string]'
    $date = [string]$Session["LastDate"]
    if ($BeforeStart) { $output.Add("# 開始前に表示されていた字幕") }
    foreach ($entry in $Entries) {
        if ($useTimestamp -and -not $BeforeStart) {
            $at = $entry.Time
            if ($null -eq $at) { $at = Get-CaptionNow }
            $today = ([datetime]$at).ToString("yyyy-MM-dd", $script:LcCulture)
            if (-not [string]::IsNullOrEmpty($date) -and $today -cne $date) {
                $output.Add("# 日付: " + $today)
            }
            $date = $today
            $output.Add("[" + ([datetime]$at).ToString("HH:mm:ss", $script:LcCulture) + "] " + [string]$entry.Text)
        } else {
            $output.Add([string]$entry.Text)
        }
    }
    if ($BeforeStart) { $output.Add("# ここから記録") }
    $text = (($output | ForEach-Object { [string]$_ + $crlf }) -join "")
    Add-CaptionFileText -Path $Session.Path -Text $text
    # 重なり判定には時刻を付ける前の、画面に表示された行全体を残します。
    foreach ($entry in $Entries) {
        if ($entry.Replace -and $Session.State.History.Count -gt 0) {
            $Session.State.History[$Session.State.History.Count - 1] = [string]$entry.Display
            $Session.State.Count++
        } else {
            Add-CaptionHistory -State $Session.State -Lines ([string[]]@([string]$entry.Display))
        }
    }
    if ($useTimestamp) { $Session["LastDate"] = $date }
    if ($null -ne $script:LcOnLine) {
        foreach ($line in $output) {
            & $script:LcOnLine ([string]$line)
        }
    }
}

function New-CaptionEntry {
    param([string]$Text, $Time = $null, [AllowNull()][string]$Display = $null, [bool]$Replace = $false)
    if (-not $PSBoundParameters.ContainsKey('Display')) { $Display = $Text }
    return @{ Text = $Text; Time = $Time; Display = [string]$Display; Replace = $Replace }
}

function Write-CaptionSessionLines {
    param($Session, [AllowNull()][AllowEmptyCollection()][string[]]$Lines = @())
    if ($null -eq $Lines -or $Lines.Count -eq 0) { return }
    $now = Get-CaptionNow
    $entries = New-Object 'System.Collections.Generic.List[object]'
    foreach ($line in $Lines) { $entries.Add((New-CaptionEntry -Text ([string]$line) -Time $now)) }
    Write-CaptionEntries -Session $Session -Entries ($entries.ToArray())
}

function Get-CaptionPendingOutput {
    param($State)
    $pending = [string]$State.Pending
    if ([string]::IsNullOrEmpty($pending)) { return "" }
    if (-not [bool]$State.TailSaved) { return $pending }
    $base = [string]$State.TailBaseline
    if ([string]::Equals($pending, $base, [System.StringComparison]::Ordinal)) { return "" }
    if ($base.Length -gt 0 -and $pending.StartsWith($base, [System.StringComparison]::Ordinal)) {
        return $pending.Substring($base.Length).Trim()
    }
    return $pending
}

function Find-CaptionSavedTail {
    param($State, [string[]]$Lines)
    [string[]]$previous = @($State.LastScreen)
    if ($previous.Count -eq 0) { $previous = [string[]]$State.History.ToArray() }
    $best = -1
    $bestScore = -1
    foreach ($p in 0..($Lines.Count - 1)) {
        if ($p -ge $previous.Count) { break }
        $start = $previous.Count - 1 - $p
        $same = $true
        foreach ($k in 0..$p) {
            if ($k -eq $p) { break }
            if (-not [string]::Equals([string]$previous[$start + $k], [string]$Lines[$k], [System.StringComparison]::Ordinal)) {
                $same = $false
                break
            }
        }
        if (-not $same) { continue }
        $line = [string]$Lines[$p]
        $score = 0
        if ([string]::Equals($line, [string]$State.Pending, [System.StringComparison]::Ordinal)) {
            $score = 100
        } elseif ([string]::Equals($line, [string]$State.TailBaseline, [System.StringComparison]::Ordinal)) {
            $score = 95
        } elseif ($State.TailBaseline.Length -gt 0 -and $line.StartsWith([string]$State.TailBaseline, [System.StringComparison]::Ordinal)) {
            $score = 80
        }
        if ($p -gt 0) { $score += 30 + [Math]::Min($p, 29) }
        if ($score -gt $bestScore) {
            $bestScore = $score
            $best = $p
        }
    }
    if ($best -lt 0) {
        # 前の画面との重なりがなければ、保存済みの画面の行から探します。
        $history = [string[]]$State.History.ToArray()
        foreach ($p in 0..($Lines.Count - 1)) {
            if ($p -ge $history.Count) { break }
            $start = $history.Count - 1 - $p
            $same = $true
            foreach ($k in 0..$p) {
                if ($k -eq $p) { break }
                if (-not [string]::Equals([string]$history[$start + $k], [string]$Lines[$k], [System.StringComparison]::Ordinal)) {
                    $same = $false
                    break
                }
            }
            if ($same) {
                $score = $p
                if ($p -gt 0) { $score += 30 }
                if ([string]::Equals([string]$Lines[$p], [string]$State.TailBaseline, [System.StringComparison]::Ordinal)) { $score += 100 }
                if ($score -gt $bestScore) { $bestScore = $score; $best = $p }
            }
        }
    }
    return $best
}

function Save-CaptionPending {
    param($Session, [switch]$Final)
    $state = $Session.State
    $text = Get-CaptionPendingOutput -State $state
    if ([string]::IsNullOrEmpty($text)) { return }
    $wasSaved = [bool]$state.TailSaved
    $skip = $false
    if ($Final -and -not $wasSaved -and $state.History.Count -gt 0) {
        $last = [string]$state.History[$state.History.Count - 1]
        if ([string]::Equals($text, $last, [System.StringComparison]::Ordinal)) { $skip = $true }
    }
    if (-not $skip) {
        $at = $state.PendingTime
        if ($null -eq $at) { $at = Get-CaptionNow }
        $entry = New-CaptionEntry -Text $text -Time $at -Display ([string]$state.Pending) -Replace $wasSaved
        Write-CaptionEntries -Session $Session -Entries ([object[]]@($entry))
    }
    $state.TailSaved = $true
    $state.TailBaseline = [string]$state.Pending
}

function Save-CaptionSettledLine {
    param($Session)
    if ($null -eq $Session -or $Session.State.Closed) { return }
    $state = $Session.State
    if ([string]::IsNullOrEmpty((Get-CaptionPendingOutput -State $state))) { return }
    if ($null -eq $state.ChangedTime) { return }
    $seconds = 3
    if ($Session.ContainsKey("SettleSeconds")) { $seconds = [int]$Session["SettleSeconds"] }
    $now = Get-CaptionNow
    $elapsed = ($now - [datetime]$state.ChangedTime).TotalSeconds
    if ($elapsed -lt 0) {
        $state.ChangedTime = $now
        return
    }
    if ($elapsed -ge $seconds) { Save-CaptionPending -Session $Session }
}

function Update-CaptionSession {
    param($Session, [AllowNull()][AllowEmptyString()][string]$Text)
    $state = $Session.State
    if ($state.Closed) { return }
    $now = Get-CaptionNow
    [string[]]$lines = @(Split-CaptionText -Text $Text)
    $useTimestamp = $true
    if ($Session.ContainsKey("Timestamp")) { $useTimestamp = [bool]$Session["Timestamp"] }

    if (-not $state.Initialized) {
        if ($lines.Count -gt 0) {
            [string[]]$initial = @()
            if ($lines.Count -gt 1) { $initial = $lines[0..($lines.Count - 2)] }
            $entries = New-Object 'System.Collections.Generic.List[object]'
            foreach ($line in $initial) { $entries.Add((New-CaptionEntry -Text $line -Time $now)) }
            if ($entries.Count -gt 0) {
                Write-CaptionEntries -Session $Session -Entries ($entries.ToArray()) -BeforeStart:$useTimestamp
            }
            $state.Pending = [string]$lines[$lines.Count - 1]
            $state.PendingTime = $now
            $state.ChangedTime = $now
            $state.TailSaved = $false
            $state.TailBaseline = ""
        }
        $state.Initialized = $true
    } elseif ($lines.Count -gt 0) {
        $lastIndex = $lines.Count - 1
        $last = [string]$lines[$lastIndex]
        $entries = New-Object 'System.Collections.Generic.List[object]'
        $continues = $false

        if ($state.TailSaved) {
            $p = Find-CaptionSavedTail -State $state -Lines $lines
            if ($p -ge 0) {
                $candidate = @{ Pending = [string]$lines[$p]; TailSaved = $true; TailBaseline = [string]$state.TailBaseline }
                $delta = Get-CaptionPendingOutput -State $candidate
                $deltaTime = $now
                if (-not [string]::IsNullOrEmpty((Get-CaptionPendingOutput -State $state)) -and $null -ne $state.PendingTime) {
                    $deltaTime = $state.PendingTime
                }
                if ([string]::IsNullOrEmpty($delta)) { $deltaTime = $now }

                if ($p -eq $lastIndex) {
                    if (-not [string]::Equals($last, [string]$state.Pending, [System.StringComparison]::Ordinal)) {
                        $state.ChangedTime = $now
                    }
                    $state.Pending = $last
                    $state.PendingTime = $deltaTime
                    $continues = $true
                } else {
                    if (-not [string]::IsNullOrEmpty($delta)) {
                        $entries.Add((New-CaptionEntry -Text $delta -Time $deltaTime -Display ([string]$lines[$p]) -Replace $true))
                    } elseif (-not [string]::Equals([string]$lines[$p], [string]$state.TailBaseline, [System.StringComparison]::Ordinal) -and $state.History.Count -gt 0) {
                        $state.History[$state.History.Count - 1] = [string]$lines[$p]
                    }
                    foreach ($k in ($p + 1)..$lastIndex) {
                        if ($k -lt $lastIndex) { $entries.Add((New-CaptionEntry -Text ([string]$lines[$k]) -Time $now)) }
                    }
                }
            } else {
                # 前の画面がすべて流れた場合。保存済みの行に未保存の続きがあれば先に残します。
                $delta = Get-CaptionPendingOutput -State $state
                if (-not [string]::IsNullOrEmpty($delta)) {
                    $entries.Add((New-CaptionEntry -Text $delta -Time $state.PendingTime -Display ([string]$state.Pending) -Replace $true))
                }
                foreach ($k in 0..$lastIndex) {
                    if ($k -lt $lastIndex) { $entries.Add((New-CaptionEntry -Text ([string]$lines[$k]) -Time $now)) }
                }
            }
        } else {
            $update = Get-CaptionUpdate -State $state -Text $Text
            [string[]]$newLines = @($update.Lines)
            if ($newLines.Count -gt 0) {
                $first = $true
                foreach ($line in $newLines) {
                    $at = $now
                    if ($first -and -not [string]::IsNullOrEmpty([string]$state.Pending) -and $null -ne $state.PendingTime) {
                        $at = $state.PendingTime
                    }
                    $entries.Add((New-CaptionEntry -Text ([string]$line) -Time $at))
                    $first = $false
                }
            } elseif (-not [string]::IsNullOrEmpty([string]$state.Pending)) {
                # 確定した行が増えていなければ、最後の行は同じ位置の訂正とみなします。
                $continues = $true
                if (-not [string]::Equals($last, [string]$state.Pending, [System.StringComparison]::Ordinal)) {
                    $state.ChangedTime = $now
                }
                $state.Pending = $last
            }
        }

        if ($entries.Count -gt 0) {
            Write-CaptionEntries -Session $Session -Entries ($entries.ToArray())
        }
        if (-not $continues) {
            $state.Pending = $last
            $state.PendingTime = $now
            $state.ChangedTime = $now
            $state.TailSaved = $false
            $state.TailBaseline = ""
        }
    }

    if ($lines.Count -gt 0) {
        if ($lines.Count -gt 100) { $state.LastScreen = [string[]]$lines[($lines.Count - 100)..($lines.Count - 1)] }
        else { $state.LastScreen = [string[]]$lines }
    }
    Save-CaptionSettledLine -Session $Session
}

function Complete-CaptionFile {
    param($Session)
    if ($null -eq $Session -or $Session.State.Closed) { return }
    Save-CaptionPending -Session $Session -Final
    $Session.State.Pending = ""
    $crlf = [string][char]13 + [string][char]10
    Add-CaptionFileText -Path $Session.Path -Text ("# 終了 " + (Get-CaptionTimeText) + $crlf)
    $Session.State.Closed = $true
}

function Write-CaptionNotice {
    param([string]$Message)
    if ($null -ne $script:LcOnNotice) { & $script:LcOnNotice $Message }
}

$script:LcFolderPickerCs = @"
using System;
using System.Runtime.InteropServices;

public class ModernFolderPickerLiveCaptions {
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

# ---- UI オートメーション ----

function Initialize-CaptionAutomation {
    Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes -ErrorAction Stop
}

function Get-CaptionProcesses {
    @(Get-Process -Name "LiveCaptions" -ErrorAction SilentlyContinue)
}

function Get-CaptionSessionProcesses {
    param($Session)
    $all = @(Get-CaptionProcesses)
    foreach ($p in $all) {
        if ($Session.ProcessIds -contains [int]$p.Id) { $p }
    }
}

function Find-CaptionWindows {
    param([int[]]$ProcessIds)
    foreach ($processId in $ProcessIds) {
        $condition = New-Object System.Windows.Automation.PropertyCondition(
            [System.Windows.Automation.AutomationElement]::ProcessIdProperty, [int]$processId)
        $found = [System.Windows.Automation.AutomationElement]::RootElement.FindAll(
            [System.Windows.Automation.TreeScope]::Children, $condition)
        foreach ($window in $found) { $window }
    }
}

function Find-CaptionElement {
    param($Session)
    $windows = @(Find-CaptionWindows -ProcessIds ([int[]]$Session.ProcessIds))
    $idCondition = New-Object System.Windows.Automation.PropertyCondition(
        [System.Windows.Automation.AutomationElement]::AutomationIdProperty, "CaptionsTextBlock")
    foreach ($window in $windows) {
        try {
            $primary = $window.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $idCondition)
            if ($null -ne $primary) {
                return @{ Window = $window; Element = $primary; Fallback = $false; HasWindows = $true }
            }
        } catch {
            # 消えた窓は飛ばして、ほかの窓を探します。
        }
    }

    $textCondition = New-Object System.Windows.Automation.PropertyCondition(
        [System.Windows.Automation.AutomationElement]::ControlTypeProperty,
        [System.Windows.Automation.ControlType]::Text)
    $best = $null
    $bestWindow = $null
    $bestLength = 0
    foreach ($window in $windows) {
        try {
            $texts = $window.FindAll([System.Windows.Automation.TreeScope]::Descendants, $textCondition)
            foreach ($item in $texts) {
                try {
                    $name = [string]$item.Current.Name
                    if ($name.Length -gt $bestLength) {
                        $best = $item
                        $bestWindow = $window
                        $bestLength = $name.Length
                    }
                } catch { }
            }
        } catch { }
    }
    return @{
        Window     = $bestWindow
        Element    = $best
        Fallback   = ($null -ne $best)
        HasWindows = ($windows.Count -gt 0)
    }
}

function Set-CaptionFoundElement {
    param($Session, $Found)
    $Session.Window = $Found.Window
    $Session.Element = $Found.Element
    $changed = (-not $Session.Ready) -or ($Session.Fallback -ne [bool]$Found.Fallback)
    $Session.Fallback = [bool]$Found.Fallback
    if ($null -ne $Found.Element) {
        $Session.Ready = $true
        if ($changed) {
            if ($Session.Fallback) {
                Write-CaptionNotice "CaptionsTextBlock が見つからないため、最も長い文字の部品を使います。"
            } else {
                Write-CaptionNotice "字幕の読み取りを始めました。"
            }
        }
    }
}

function Start-CaptionSession {
    param(
        [string]$OutputDir = $script:LcDefaultDir,
        [string]$ExplicitFile = "",
        [bool]$DoNotStart = $false,
        [bool]$Timestamp = $true,
        [int]$SettleSeconds = 3
    )
    Initialize-CaptionAutomation
    $processes = @(Get-CaptionProcesses)
    if ($processes.Count -eq 0) {
        if ($DoNotStart) {
            throw "ライブキャプションが起動していません。Win+Ctrl+L で起動してから、もう一度開始してください。"
        }
        $launched = Start-Process -FilePath "LiveCaptions.exe" -PassThru -ErrorAction Stop
        $processes = @(Get-CaptionProcesses)
        if ($processes.Count -eq 0 -and $null -ne $launched) { $processes = @($launched) }
    }

    $path = New-CaptionFile -OutputDir $OutputDir -ExplicitFile $ExplicitFile
    $session = @{
        Path               = $path
        State              = (New-CaptionState)
        ProcessIds         = [int[]]@($processes | ForEach-Object { [int]$_.Id })
        Window             = $null
        Element            = $null
        Fallback           = $false
        Ready              = $false
        Stopped            = $false
        Clock              = [System.Diagnostics.Stopwatch]::StartNew()
        MissingAt          = $null
        WindowMissingAt    = $null
        LastFallbackCheck  = 0
        Timestamp          = $Timestamp
        SettleSeconds      = $SettleSeconds
        LastDate           = $script:LcLastHeaderDate
    }
    return $session
}

function Invoke-CaptionPoll {
    param($Session, [switch]$Final)
    if ($Session.Stopped) { return "stopped" }
    $now = $Session.Clock.Elapsed.TotalSeconds
    $alive = @(Get-CaptionSessionProcesses -Session $Session)

    # 起動直後にプロセスが入れ替わった場合に備えます。
    if ($alive.Count -eq 0 -and -not $Session.Ready) {
        $alive = @(Get-CaptionProcesses)
        if ($alive.Count -gt 0) {
            $Session.ProcessIds = [int[]]@($alive | ForEach-Object { [int]$_.Id })
        }
    }

    $text = $null
    $readOk = $false

    if ($alive.Count -gt 0 -and $null -ne $Session.Element) {
        if ($Session.Fallback -and ($now - [double]$Session.LastFallbackCheck) -ge 2) {
            $Session.LastFallbackCheck = $now
            try {
                $again = Find-CaptionElement -Session $Session
                if ($null -ne $again.Element) {
                    Set-CaptionFoundElement -Session $Session -Found $again
                }
            } catch { }
        }
        try {
            $processId = [int]$Session.Element.Current.ProcessId
            if ($Session.ProcessIds -notcontains $processId) { throw "字幕の部品が無効になりました。" }
            [void]$Session.Window.Current.ProcessId
            $text = [string]$Session.Element.Current.Name
            $readOk = $true
        } catch {
            $Session.Element = $null
            $readOk = $false
        }
    }

    $hasWindows = $readOk
    if ($alive.Count -gt 0 -and -not $readOk) {
        try {
            $found = Find-CaptionElement -Session $Session
            $hasWindows = [bool]$found.HasWindows
            if ($null -ne $found.Element) {
                Set-CaptionFoundElement -Session $Session -Found $found
                $text = [string]$Session.Element.Current.Name
                $readOk = $true
            }
        } catch {
            $Session.Element = $null
            $readOk = $false
        }
    }

    if ($readOk) {
        $Session.MissingAt = $null
        $Session.WindowMissingAt = $null
        Update-CaptionSession -Session $Session -Text $text
        return "continue"
    }

    if ($alive.Count -gt 0 -and -not $Final) { Save-CaptionSettledLine -Session $Session }
    if ($Final) { return "continue" }

    if ($null -eq $Session.MissingAt) {
        $Session.MissingAt = $now
        if ($Session.Ready) { Write-CaptionNotice "字幕の部品を探し直しています。" }
    }

    if ($alive.Count -eq 0) {
        if ($Session.Ready -or $now -ge 5) { return "closed" }
        return "continue"
    }

    if ($Session.Ready) {
        if (-not $hasWindows) {
            if ($null -eq $Session.WindowMissingAt) { $Session.WindowMissingAt = $now }
            if (($now - [double]$Session.WindowMissingAt) -ge 5) { return "closed" }
        } else {
            $Session.WindowMissingAt = $null
        }
        return "continue"
    }

    if ($now -ge 30) { return "timeout" }
    return "continue"
}

function Stop-CaptionSession {
    param($Session, [switch]$SkipRead)
    if ($null -eq $Session -or $Session.Stopped) { return }
    try {
        if (-not $SkipRead) {
            try {
                [void](Invoke-CaptionPoll -Session $Session -Final)
            } catch {
                Write-CaptionNotice "最後の読み取りまたは書き込みでエラーになりました: $($_.Exception.Message)"
            }
        }
    } finally {
        $Session.Stopped = $true
        try {
            Complete-CaptionFile -Session $Session
        } catch {
            # 書き込みに失敗したら、もう一度終了処理を試せるようにします。
            $Session.Stopped = $false
            throw
        }
    }
}

# ---- フォーム ----

function Initialize-CaptionGui {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    try { [System.Windows.Forms.Application]::EnableVisualStyles() } catch { }
    if (-not ("LiveCaptionsDpi" -as [type])) {
        try {
            Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class LiveCaptionsDpi {
    [DllImport("user32.dll")]
    public static extern bool SetProcessDPIAware();
}
"@ -Language CSharp
            [void][LiveCaptionsDpi]::SetProcessDPIAware()
        } catch { }
    }
    if (-not ("ModernFolderPickerLiveCaptions" -as [type])) {
        try {
            Add-Type -TypeDefinition $script:LcFolderPickerCs -Language CSharp -ReferencedAssemblies @("System.Windows.Forms")
        } catch { }
    }
}

function New-CaptionLabel {
    param([string]$Text, [int]$X, [int]$Y, [int]$W, [int]$H = 22)
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $Text
    $l.Location = New-Object System.Drawing.Point($X, $Y)
    $l.Size = New-Object System.Drawing.Size($W, $H)
    $l.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    return $l
}

function New-CaptionButton {
    param([string]$Text, [int]$X, [int]$Y, [int]$W, [int]$H = 28)
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text
    $b.Location = New-Object System.Drawing.Point($X, $Y)
    $b.Size = New-Object System.Drawing.Size($W, $H)
    return $b
}

function Write-CaptionGuiLog {
    param([string]$Message)
    if (-not $script:LcUi.ContainsKey("txtLog")) { return }
    $log = $script:LcUi["txtLog"]
    if ($log.IsDisposed) { return }
    if ($log.TextLength -gt 200000) {
        $cut = $log.Text.IndexOf([string][char]10, 100000)
        if ($cut -ge 0) { $log.Text = $log.Text.Substring($cut + 1) }
    }
    $log.AppendText($Message + [Environment]::NewLine)
    $log.SelectionStart = $log.Text.Length
    $log.ScrollToCaret()
    if ($null -ne $script:LcSession) {
        $script:LcUi["lblCount"].Text = "追記した行数: " + $script:LcSession.State.Count
    }
}

function Set-CaptionGuiState {
    param([string]$State)
    $ui = $script:LcUi
    $ui["lblStatus"].Text = $State
    $recording = ($State -eq "記録中")
    $ui["btnStart"].Enabled = -not $recording
    $ui["btnStop"].Enabled = $recording
    $ui["txtOut"].Enabled = -not $recording
    $ui["btnOut"].Enabled = -not $recording
    $ui["btnDefault"].Enabled = -not $recording
    $ui["numInterval"].Enabled = -not $recording
    if ($ui.ContainsKey("chkTimestamp")) { $ui["chkTimestamp"].Enabled = -not $recording }
    if ($ui.ContainsKey("numSettle")) { $ui["numSettle"].Enabled = -not $recording }
}

function Save-CaptionGuiConfig {
    $ui = $script:LcUi
    try {
        $dir = $ui["txtOut"].Text.Trim().Trim('"')
        if (-not [string]::IsNullOrWhiteSpace($dir)) {
            $resolved = Resolve-CaptionPath -Path $dir
            if ([string]::Equals($resolved, [System.IO.Path]::GetFullPath($script:LcDefaultDir), [System.StringComparison]::OrdinalIgnoreCase)) {
                $dir = ""
            }
        }
        Save-LiveCaptionsConfig -Values @{
            OutputDir  = $dir
            IntervalMs = [int]$ui["numInterval"].Value
            Timestamp  = [bool]$ui["chkTimestamp"].Checked
            SettleSeconds = [int]$ui["numSettle"].Value
        }
    } catch {
        Write-CaptionGuiLog "設定ファイルを保存できませんでした: $($_.Exception.Message)"
    }
}

function Stop-CaptionGui {
    param([string]$Reason = "停止しました。", [switch]$SkipRead)
    $ui = $script:LcUi
    $ui["timer"].Stop()
    $session = $script:LcSession
    if ($null -ne $session -and -not $session.State.Closed) {
        try {
            Stop-CaptionSession -Session $session -SkipRead:$SkipRead
            Write-CaptionGuiLog $Reason
        } catch {
            Write-CaptionGuiLog "終了時の書き込みに失敗しました: $($_.Exception.Message)"
            Set-CaptionGuiState -State "記録中"
            return $false
        }
    }
    Set-CaptionGuiState -State "終了"
    return $true
}

function Start-CaptionGui {
    if ($null -ne $script:LcSession -and -not $script:LcSession.State.Closed) { return }
    $ui = $script:LcUi
    try {
        $dir = $ui["txtOut"].Text.Trim().Trim('"')
        if ([string]::IsNullOrWhiteSpace($dir)) {
            $dir = $script:LcDefaultDir
            $ui["txtOut"].Text = $dir
        }
        $dir = Resolve-CaptionPath -Path $dir
        $explicit = ""
        if (-not $script:LcExplicitUsed -and -not [string]::IsNullOrWhiteSpace($OutFile)) {
            $explicit = $OutFile
        }
        $ui["txtLog"].Clear()
        $ui["lblCount"].Text = "追記した行数: 0"
        $session = Start-CaptionSession -OutputDir $dir -ExplicitFile $explicit -DoNotStart ([bool]$NoStart) -Timestamp ([bool]$ui["chkTimestamp"].Checked) -SettleSeconds ([int]$ui["numSettle"].Value)
        $script:LcSession = $session
        if ($explicit) { $script:LcExplicitUsed = $true }
        $ui["txtFile"].Text = $session.Path
        Save-CaptionGuiConfig
        Set-CaptionGuiState -State "記録中"
        Write-CaptionGuiLog ("記録中: " + $session.Path)
        $ui["timer"].Interval = [int]$ui["numInterval"].Value
        $ui["timer"].Start()
    } catch {
        Set-CaptionGuiState -State "待機"
        Write-CaptionGuiLog ("エラー: " + $_.Exception.Message)
        [void][System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "ライブキャプション記録", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
    }
}

function Invoke-CaptionGuiTick {
    if ($script:LcTickBusy) { return }
    $session = $script:LcSession
    if ($null -eq $session -or $session.Stopped) { return }
    $script:LcTickBusy = $true
    try {
        $result = Invoke-CaptionPoll -Session $session
        if ($result -eq "closed") {
            [void](Stop-CaptionGui -Reason "ライブキャプションが閉じたため、記録を終了しました。" -SkipRead)
        } elseif ($result -eq "timeout") {
            [void](Stop-CaptionGui -Reason "30秒待ってもライブキャプションの字幕が見つからなかったため、記録を終了しました。" -SkipRead)
        }
    } catch {
        $message = $_.Exception.Message
        Write-CaptionGuiLog ("エラー: " + $message)
        [void](Stop-CaptionGui -Reason "エラーのため、記録を終了しました。" -SkipRead)
    } finally {
        $script:LcTickBusy = $false
    }
}

function New-LiveCaptionsForm {
    Initialize-CaptionGui
    $cfg = Load-LiveCaptionsConfig

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "ライブキャプション記録（字幕をテキストファイルに保存）"
    $form.Font = New-Object System.Drawing.Font("Yu Gothic UI", 9)
    $form.StartPosition = "CenterScreen"
    $form.FormBorderStyle = "FixedDialog"
    $form.MaximizeBox = $false
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::None
    $form.ClientSize = New-Object System.Drawing.Size(760, 620)

    $form.Controls.Add((New-CaptionLabel -Text "出力フォルダ:" -X 16 -Y 16 -W 150))
    $txtOut = New-Object System.Windows.Forms.TextBox
    $txtOut.Name = "txtOut"
    $txtOut.Location = New-Object System.Drawing.Point(170, 16)
    $txtOut.Size = New-Object System.Drawing.Size(460, 24)
    $savedDir = [string](Get-CfgValue -Cfg $cfg -Name "OutputDir" -Default "")
    if ([string]::IsNullOrWhiteSpace($savedDir)) { $txtOut.Text = $script:LcDefaultDir }
    else { $txtOut.Text = $savedDir }
    $form.Controls.Add($txtOut)

    $btnOut = New-CaptionButton -Text "参照..." -X 648 -Y 14 -W 96
    $btnOut.Name = "btnOut"
    $form.Controls.Add($btnOut)

    $btnDefault = New-CaptionButton -Text "既定のフォルダに戻す" -X 170 -Y 48 -W 160
    $btnDefault.Name = "btnDefault"
    $form.Controls.Add($btnDefault)

    $btnSave = New-CaptionButton -Text "設定を保存" -X 340 -Y 48 -W 110
    $btnSave.Name = "btnSave"
    $form.Controls.Add($btnSave)

    $form.Controls.Add((New-CaptionLabel -Text "出力は UTF-8 (BOMなし)・改行 CRLF です。" -X 460 -Y 50 -W 284))

    $grpStatus = New-Object System.Windows.Forms.GroupBox
    $grpStatus.Name = "grpStatus"
    $grpStatus.Text = "記録の状態"
    $grpStatus.Location = New-Object System.Drawing.Point(16, 90)
    $grpStatus.Size = New-Object System.Drawing.Size(728, 156)
    $form.Controls.Add($grpStatus)

    $grpStatus.Controls.Add((New-CaptionLabel -Text "記録ファイル:" -X 16 -Y 28 -W 136))
    $txtFile = New-Object System.Windows.Forms.TextBox
    $txtFile.Name = "txtFile"
    $txtFile.Location = New-Object System.Drawing.Point(154, 28)
    $txtFile.Size = New-Object System.Drawing.Size(558, 24)
    $txtFile.ReadOnly = $true
    $txtFile.BackColor = [System.Drawing.Color]::White
    $grpStatus.Controls.Add($txtFile)

    $grpStatus.Controls.Add((New-CaptionLabel -Text "状態:" -X 16 -Y 62 -W 136))
    $lblStatus = New-CaptionLabel -Text "待機" -X 154 -Y 62 -W 80
    $lblStatus.Name = "lblStatus"
    $grpStatus.Controls.Add($lblStatus)

    $lblCount = New-CaptionLabel -Text "追記した行数: 0" -X 240 -Y 62 -W 170
    $lblCount.Name = "lblCount"
    $grpStatus.Controls.Add($lblCount)

    $grpStatus.Controls.Add((New-CaptionLabel -Text "読み取り間隔 (ミリ秒):" -X 470 -Y 62 -W 150))
    $numInterval = New-Object System.Windows.Forms.NumericUpDown
    $numInterval.Name = "numInterval"
    $numInterval.Location = New-Object System.Drawing.Point(622, 61)
    $numInterval.Size = New-Object System.Drawing.Size(90, 24)
    $numInterval.Minimum = 100
    $numInterval.Maximum = 3600000
    $numInterval.Increment = 100
    $intervalValue = 500
    $savedInterval = 0
    if ([int]::TryParse([string](Get-CfgValue -Cfg $cfg -Name "IntervalMs" -Default 500), [ref]$savedInterval)) {
        if ($savedInterval -ge 100 -and $savedInterval -le 3600000) { $intervalValue = $savedInterval }
    }
    if ($script:LcIntervalSpecified) { $intervalValue = $IntervalMs }
    $numInterval.Value = $intervalValue
    $grpStatus.Controls.Add($numInterval)

    $grpStatus.Controls.Add((New-CaptionLabel -Text "開始ごとに新しいファイルを作ります。ライブキャプションを閉じると記録も終わります。" -X 16 -Y 94 -W 696))

    $grpStatus.Controls.Add((New-CaptionLabel -Text "保存までの静止 (秒):" -X 470 -Y 124 -W 150))
    $numSettle = New-Object System.Windows.Forms.NumericUpDown
    $numSettle.Name = "numSettle"
    $numSettle.Location = New-Object System.Drawing.Point(622, 123)
    $numSettle.Size = New-Object System.Drawing.Size(90, 24)
    $numSettle.Minimum = 1
    $numSettle.Maximum = 3600
    $settleValue = Get-SavedCaptionSettleSeconds
    if ($script:LcSettleSpecified) { $settleValue = $SettleSeconds }
    $numSettle.Value = $settleValue
    $grpStatus.Controls.Add($numSettle)
    $grpStatus.Controls.Add((New-CaptionLabel -Text "最後の行がこの秒数だけ変わらなければ保存します。" -X 16 -Y 124 -W 440))

    $btnStart = New-CaptionButton -Text "開始" -X 16 -Y 260 -W 120 -H 32
    $btnStart.Name = "btnStart"
    $btnStop = New-CaptionButton -Text "停止" -X 146 -Y 260 -W 100 -H 32
    $btnStop.Name = "btnStop"
    $btnStop.Enabled = $false
    $btnOpen = New-CaptionButton -Text "フォルダを開く" -X 256 -Y 260 -W 160 -H 32
    $btnOpen.Name = "btnOpen"
    $form.Controls.Add($btnStart)
    $form.Controls.Add($btnStop)
    $form.Controls.Add($btnOpen)

    $chkTimestamp = New-Object System.Windows.Forms.CheckBox
    $chkTimestamp.Name = "chkTimestamp"
    $chkTimestamp.Text = "各行に時刻を付ける"
    $chkTimestamp.Location = New-Object System.Drawing.Point(440, 263)
    $chkTimestamp.Size = New-Object System.Drawing.Size(240, 28)
    $chkTimestamp.Checked = (Get-SavedCaptionTimestamp)
    if ($NoTimestamp) { $chkTimestamp.Checked = $false }
    $form.Controls.Add($chkTimestamp)

    $grpLog = New-Object System.Windows.Forms.GroupBox
    $grpLog.Name = "grpLog"
    $grpLog.Text = "追記した行"
    $grpLog.Location = New-Object System.Drawing.Point(16, 306)
    $grpLog.Size = New-Object System.Drawing.Size(728, 296)
    $form.Controls.Add($grpLog)

    $txtLog = New-Object System.Windows.Forms.TextBox
    $txtLog.Name = "txtLog"
    $txtLog.Location = New-Object System.Drawing.Point(16, 26)
    $txtLog.Size = New-Object System.Drawing.Size(696, 254)
    $txtLog.Multiline = $true
    $txtLog.ScrollBars = "Vertical"
    $txtLog.ReadOnly = $true
    $txtLog.BackColor = [System.Drawing.Color]::White
    $txtLog.MaxLength = 0
    $grpLog.Controls.Add($txtLog)

    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = $intervalValue

    $script:LcUi = @{
        form = $form; txtOut = $txtOut; btnOut = $btnOut; btnDefault = $btnDefault
        txtFile = $txtFile; lblStatus = $lblStatus; lblCount = $lblCount
        numInterval = $numInterval; btnStart = $btnStart; btnStop = $btnStop
        btnOpen = $btnOpen; txtLog = $txtLog; timer = $timer; chkTimestamp = $chkTimestamp; numSettle = $numSettle
    }
    $script:LcTickBusy = $false
    $script:LcOnLine = { param([string]$line) Write-CaptionGuiLog $line }
    $script:LcOnNotice = { param([string]$message) Write-CaptionGuiLog $message }

    $btnOut.Add_Click({
        $initial = $script:LcUi["txtOut"].Text.Trim()
        if ([string]::IsNullOrWhiteSpace($initial)) { $initial = $script:LcDefaultDir }
        $selected = $null
        if ("ModernFolderPickerLiveCaptions" -as [type]) {
            $selected = [ModernFolderPickerLiveCaptions]::ShowDialog("出力フォルダを選択してください", $initial)
        } else {
            $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
            try {
                $dlg.Description = "出力フォルダを選択してください"
                if (Test-Path -LiteralPath $initial -PathType Container) { $dlg.SelectedPath = $initial }
                if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $selected = $dlg.SelectedPath }
            } finally { $dlg.Dispose() }
        }
        if ($selected) { $script:LcUi["txtOut"].Text = $selected }
    })

    $btnDefault.Add_Click({ $script:LcUi["txtOut"].Text = $script:LcDefaultDir })
    $btnSave.Add_Click({ Save-CaptionGuiConfig })
    $btnStart.Add_Click({ Start-CaptionGui })
    $btnStop.Add_Click({ [void](Stop-CaptionGui -Reason "記録を停止しました。") })
    $timer.Add_Tick({ Invoke-CaptionGuiTick })

    $btnOpen.Add_Click({
        try {
            $p = ""
            if ($null -ne $script:LcSession -and -not $script:LcSession.Stopped) {
                $p = [System.IO.Path]::GetDirectoryName($script:LcSession.Path)
            } else {
                $p = $script:LcUi["txtOut"].Text.Trim().Trim('"')
                if ([string]::IsNullOrWhiteSpace($p)) { $p = $script:LcDefaultDir }
                $p = Resolve-CaptionPath -Path $p
            }
            if (-not (Test-Path -LiteralPath $p -PathType Container) -and $null -ne $script:LcSession) {
                $previous = [System.IO.Path]::GetDirectoryName($script:LcSession.Path)
                if (Test-Path -LiteralPath $previous -PathType Container) { $p = $previous }
            }
            if (-not (Test-Path -LiteralPath $p -PathType Container)) {
                [void][System.Windows.Forms.MessageBox]::Show("出力フォルダがまだありません。", "ライブキャプション記録", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
                return
            }
            $quoted = '"' + $p + '"'
            if ($p.EndsWith([string][char]92)) { $quoted = '"' + $p + '."' }
            Start-Process -FilePath "explorer.exe" -ArgumentList $quoted
        } catch {
            Write-CaptionGuiLog ("フォルダを開けませんでした: " + $_.Exception.Message)
        }
    })

    $form.Add_FormClosing({
        param($sender, $e)
        $ok = $true
        if ($null -ne $script:LcSession -and -not $script:LcSession.State.Closed) {
            $ok = Stop-CaptionGui -Reason "フォームを閉じたため、記録を終了しました。"
        }
        Save-CaptionGuiConfig
        if (-not $ok) {
            $answer = [System.Windows.Forms.MessageBox]::Show(
                "残りの字幕を書き込めませんでした。このまま閉じますか？",
                "ライブキャプション記録",
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Warning)
            if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { $e.Cancel = $true }
        }
    })

    $form.Tag = $timer
    $form.Add_Disposed({
        param($sender, $e)
        if ($null -ne $sender -and $null -ne $sender.Tag) {
            $sender.Tag.Stop()
            $sender.Tag.Dispose()
        }
    })

    if ($script:LcConfigLoadWarning) { Write-CaptionGuiLog $script:LcConfigLoadWarning }
    return $form
}

# ---- コンソール ----

function Invoke-CaptionConsole {
    $consoleUtf8 = New-Object System.Text.UTF8Encoding($false)
    $oldOutput = $null
    try {
        $oldOutput = [Console]::OutputEncoding
        [Console]::OutputEncoding = $consoleUtf8
    } catch { }

    $session = $null
    $exitCode = 0
    try {
        # Ctrl+C で停止した場合も、finally で残りの字幕を書き込みます。
        $script:LcOnLine = { param([string]$line) Write-Host $line }
        $script:LcOnNotice = { param([string]$message) Write-Host $message }

        $dir = $script:LcDefaultDir
        if ([string]::IsNullOrWhiteSpace($OutFile)) { $dir = Get-SavedCaptionOutputDir }
        else { [void](Load-LiveCaptionsConfig) }
        if ($script:LcConfigLoadWarning) { Write-Host $script:LcConfigLoadWarning }

        $interval = $IntervalMs
        if (-not $script:LcIntervalSpecified) {
            $cfg = Load-LiveCaptionsConfig
            $saved = 0
            if ([int]::TryParse([string](Get-CfgValue -Cfg $cfg -Name "IntervalMs" -Default 500), [ref]$saved)) {
                if ($saved -ge 100 -and $saved -le 3600000) { $interval = $saved }
            }
        }

        $settle = $SettleSeconds
        if (-not $script:LcSettleSpecified) { $settle = Get-SavedCaptionSettleSeconds }
        $timestamp = $true
        if ($NoTimestamp) {
            $timestamp = $false
        } else {
            $timestamp = [bool](Get-SavedCaptionTimestamp)
        }
        $session = Start-CaptionSession -OutputDir $dir -ExplicitFile $OutFile -DoNotStart ([bool]$NoStart) -Timestamp $timestamp -SettleSeconds $settle
        $script:LcSession = $session
        Write-Host ("記録中: " + $session.Path)
        Write-Host "Ctrl+C で終了します。"

        while ($true) {
            $result = Invoke-CaptionPoll -Session $session
            if ($result -eq "closed") {
                Write-Host "ライブキャプションが閉じました。"
                break
            }
            if ($result -eq "timeout") {
                Write-Host "30秒待ってもライブキャプションの字幕が見つかりませんでした。"
                $exitCode = 1
                break
            }
            $wait = [System.Diagnostics.Stopwatch]::StartNew()
            Start-Sleep -Milliseconds $interval
        }
    } catch {
        Write-Host ("エラー: " + $_.Exception.Message)
        $exitCode = 1
    } finally {
        try {
            if ($null -ne $session) {
                Stop-CaptionSession -Session $session
                Write-Host ("終了: " + $session.Path + " （" + $session.State.Count + " 行）")
            }
        } catch {
            Write-Host ("終了時の書き込みに失敗しました: " + $_.Exception.Message)
            $exitCode = 1
        }
        if ($null -ne $oldOutput) {
            try { [Console]::OutputEncoding = $oldOutput } catch { }
        }
    }
    return $exitCode
}

$script:LcIntervalSpecified = $PSBoundParameters.ContainsKey("IntervalMs")
$script:LcSettleSpecified = $PSBoundParameters.ContainsKey("SettleSeconds")
$script:LcExplicitUsed = $false

if ($MyInvocation.InvocationName -eq '.') { return }

if ($NoGui) {
    $code = Invoke-CaptionConsole
    exit $code
}

if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne [System.Threading.ApartmentState]::STA) {
    $psExe = Join-Path $PSHOME "powershell.exe"
    if (-not (Test-Path -LiteralPath $psExe)) { $psExe = Join-Path $PSHOME "pwsh.exe" }
    $argList = @("-NoProfile", "-ExecutionPolicy", "Bypass", "-STA", "-File", ('"' + $PSCommandPath + '"'))
    if ($OutFile) {
        $absolute = Resolve-CaptionPath -Path $OutFile -BaseDir (Get-Location).ProviderPath
        $argList += @("-OutFile", ('"' + $absolute + '"'))
    }
    if ($script:LcIntervalSpecified) { $argList += @("-IntervalMs", [string]$IntervalMs) }
    if ($NoStart) { $argList += "-NoStart" }
    if ($NoTimestamp) { $argList += "-NoTimestamp" }
    if ($script:LcSettleSpecified) { $argList += @("-SettleSeconds", ([string]$SettleSeconds)) }
    Start-Process -FilePath $psExe -ArgumentList $argList
    return
}

$form = New-LiveCaptionsForm
try {
    [void]$form.ShowDialog()
} finally {
    try {
        if ($null -ne $script:LcSession -and -not $script:LcSession.State.Closed) {
            Stop-CaptionSession -Session $script:LcSession
        }
    } finally {
        if ($script:LcUi.ContainsKey("timer")) {
            $script:LcUi["timer"].Stop()
            $script:LcUi["timer"].Dispose()
        }
        $form.Dispose()
    }
}
