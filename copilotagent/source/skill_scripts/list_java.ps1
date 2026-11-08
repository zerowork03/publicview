param(
    [string]$SourceRoot = '',
    [string]$OutputFolder = '',
    [string]$PythonExe = '',
    [string]$JdkPath = ''
)
$ErrorActionPreference = 'Stop'
try {
    $projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..\..'))
    if (-not (Test-Path -LiteralPath $PythonExe -PathType Leaf)) {
        throw 'Python not found. Edit PYTHON_PATH in list_java.bat to the full path of python.exe.'
    }
    $PythonExe = (Resolve-Path -LiteralPath $PythonExe).Path
    if (-not $JdkPath -or
        -not (Test-Path -LiteralPath (Join-Path $JdkPath 'bin\java.exe') -PathType Leaf) -or
        -not (Test-Path -LiteralPath (Join-Path $JdkPath 'bin\javac.exe') -PathType Leaf)) {
        throw 'JDK not found. Edit JDK_PATH in list_java.bat to the JDK folder containing bin\java.exe and bin\javac.exe.'
    }
    $JdkPath = (Resolve-Path -LiteralPath $JdkPath).Path
    & $PythonExe -c 'import sys;sys.exit(0 if sys.version_info >= (3,10) else 1)'
    if ($LASTEXITCODE -ne 0) { throw 'Python 3.10 or later is required.' }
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

    $cliArgs = @((Join-Path $PSScriptRoot 'list_java.py'), $SourceRoot, '--out', $OutputFolder, '--jdk', $JdkPath)
    Write-Host "Python: $PythonExe"
    Write-Host "JDK: $JdkPath"
    Write-Host "Source: $SourceRoot"
    Write-Host "Output: $OutputFolder"
    & $PythonExe @cliArgs
    if ($LASTEXITCODE -ne 0) { throw "Java analysis failed (exit $LASTEXITCODE)." }
    Write-Host 'Completed. CSV contains classes, methods, constructors and source locations.'
    exit 0
} catch {
    Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}
