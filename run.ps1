param([int]$Port = 8765, [string]$Python, [switch]$VerifySample)

$ErrorActionPreference = 'Stop'
if (-not $Python) {
    $localPython = Join-Path $PSScriptRoot '.venv/Scripts/python.exe'
    $node = Get-Command node -ErrorAction SilentlyContinue
    if (Test-Path -LiteralPath $localPython) {
        $Python = $localPython
    } elseif ($node) {
        $bundledPython = Join-Path (Split-Path (Split-Path $node.Source)) '../python/python.exe'
        if (Test-Path -LiteralPath $bundledPython) { $Python = $bundledPython }
    }
    if (-not $Python) { $Python = 'python' }
}
$deps = Join-Path $PSScriptRoot '.deps'
if (Test-Path -LiteralPath $deps) {
    $env:PYTHONPATH = if ($env:PYTHONPATH) { "$deps;$env:PYTHONPATH" } else { $deps }
}
if (-not $env:HF_HOME) { $env:HF_HOME = Join-Path $PSScriptRoot '.cache/huggingface' }
$env:PYTHONDONTWRITEBYTECODE = '1'
$env:PYTHONUTF8 = '1'
$appArgs = @('--port', $Port)
if ($VerifySample) { $appArgs += '--verify-sample' }
& $Python (Join-Path $PSScriptRoot 'app.py') @appArgs
exit $LASTEXITCODE
