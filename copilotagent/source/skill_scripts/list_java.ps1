param(
    [string]$SourceRoot = '',
    [string]$OutputFolder = ''
)
$ErrorActionPreference = 'Stop'
try {
    $projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..\..'))
    if ([string]::IsNullOrWhiteSpace($SourceRoot)) {
        $SourceRoot = Read-Host 'Java source folder (paste path)'
    }
    $SourceRoot = $SourceRoot.Trim().Trim('"')
    if (-not (Test-Path -LiteralPath $SourceRoot -PathType Container)) {
        throw "Source folder not found: $SourceRoot"
    }
    $SourceRoot = (Resolve-Path -LiteralPath $SourceRoot).Path
    if ([string]::IsNullOrWhiteSpace($OutputFolder)) {
        $OutputFolder = Join-Path $projectRoot 'output\java_list'
    }
    $OutputFolder = [IO.Path]::GetFullPath($OutputFolder.Trim().Trim('"'))

    # Validate each interpreter, avoiding the Windows Store alias for python.exe.
    $candidates = @()
    if ($env:PYTHON_EXE) { $candidates += @{ Exe = $env:PYTHON_EXE; Args = @() } }
    $localPython = Join-Path $projectRoot '.venv\Scripts\python.exe'
    if (Test-Path -LiteralPath $localPython) { $candidates += @{ Exe = $localPython; Args = @() } }
    foreach ($name in @('py', 'python', 'python3')) {
        $found = Get-Command $name -ErrorAction SilentlyContinue
        if ($found -and $found.Source -notlike '*\Microsoft\WindowsApps\*') {
            $prefix = @()
            if ($name -eq 'py') { $prefix = @('-3') }
            $candidates += @{ Exe = $found.Source; Args = $prefix }
        }
    }
    $selected = $null
    foreach ($candidate in $candidates) {
        $probeArgs = @($candidate.Args) + @('-c', 'import sys;sys.exit(0 if sys.version_info >= (3,10) else 1)')
        & $candidate.Exe @probeArgs 2>$null | Out-Null
        if ($LASTEXITCODE -eq 0) { $selected = $candidate; break }
    }
    if (-not $selected) { throw 'Python 3.10+ not found. Install Python or set PYTHON_EXE to python.exe.' }

    $cliArgs = @($selected.Args) + @((Join-Path $PSScriptRoot 'list_java.py'), $SourceRoot, '--out', $OutputFolder)
    # Prefer an explicit JAVA_HOME, then the project's optional JDK8.
    $jdkPath = $env:JAVA_HOME
    if (-not $jdkPath -and (Test-Path -LiteralPath (Join-Path $projectRoot 'jdk8\bin\javac.exe'))) {
        $jdkPath = Join-Path $projectRoot 'jdk8'
    }
    if ($jdkPath) { $cliArgs += @('--jdk', $jdkPath) }
    Write-Host "Source: $SourceRoot"
    Write-Host "Output: $OutputFolder"
    & $selected.Exe @cliArgs
    if ($LASTEXITCODE -ne 0) { throw "Java analysis failed (exit $LASTEXITCODE)." }
    Write-Host 'Completed. CSV contains classes, methods, constructors and source locations.'
    exit 0
} catch {
    Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}
