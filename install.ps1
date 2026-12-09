param(
    [string]$TargetDir = "",
    [string]$PythonExe = "",
    [switch]$UseChinaMirror,
    [switch]$Uninstall
)
$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$env:PYTHONUTF8 = "1"

function Find-Python {
    param([string]$Preferred)
    $candidates = @()
    if ($Preferred) {
        $resolved = Get-Command $Preferred -ErrorAction SilentlyContinue
        if ($resolved) { $candidates += $resolved.Source }
        elseif (Test-Path -LiteralPath $Preferred -PathType Leaf) { $candidates += $Preferred }
        else { throw "Cannot find the specified Python: $Preferred" }
    } else {
        foreach ($name in @("python", "python3")) {
            $found = Get-Command $name -ErrorAction SilentlyContinue
            if ($found -and $found.Source -notmatch 'WindowsApps\\python') {
                $candidates += $found.Source
            }
        }
        $launcher = Get-Command "py" -ErrorAction SilentlyContinue
        if ($launcher) {
            foreach ($version in @("-3", "-3.14", "-3.13", "-3.12", "-3.11", "-3.10")) {
                try {
                    $candidate = & $launcher.Source $version -c "import sys; print(sys.executable)" 2>$null
                    if ($LASTEXITCODE -eq 0 -and $candidate) { $candidates += $candidate.Trim() }
                } catch { }
            }
        }
    }
    foreach ($candidate in ($candidates | Select-Object -Unique)) {
        try {
            & $candidate -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" 2>$null
            if ($LASTEXITCODE -eq 0) { return $candidate }
        } catch { }
    }
    throw "Python 3.10+ was not found. Install from https://www.python.org/downloads/ and enable Add Python to PATH."
}

try {
    $python = Find-Python -Preferred $PythonExe
    $installer = Join-Path $PSScriptRoot "scripts\install.py"
    if (-not (Test-Path -LiteralPath $installer -PathType Leaf)) {
        throw "Missing scripts/install.py. Extract the complete archive before running the installer."
    }
    $installerArgs = @($installer)
    if ($TargetDir) { $installerArgs += @("--target-dir", $TargetDir) }
    if ($UseChinaMirror) { $installerArgs += "--use-china-mirror" }
    if ($Uninstall) { $installerArgs += "--uninstall" }
    & $python @installerArgs
    $result = $LASTEXITCODE
    if ($result -eq 0) { Write-Host "Word Studio: operation completed." -ForegroundColor Green }
    exit $result
} catch {
    Write-Host $_.Exception.Message -ForegroundColor Red
    exit 1
}
