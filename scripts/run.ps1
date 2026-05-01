param(
    [string]$OrderControlPath,
    [string]$DataPath,
    [string]$PythonPath
)

$ErrorActionPreference = "Stop"

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$RootDir = Split-Path -Parent $ScriptDir
$InputDir = Join-Path $RootDir "input"
$OutputDir = Join-Path $RootDir "output"
$WorkDir = Join-Path $RootDir "work"
$ConfigPath = Join-Path $ScriptDir "config.json"
$ExtractScript = Join-Path $ScriptDir "extract_order_control_raw.ps1"
$ProcessScript = Join-Path $ScriptDir "process_order_fill.py"
$RawJsonl = Join-Path $WorkDir "order_control_raw_rows.jsonl"

New-Item -ItemType Directory -Force -Path $InputDir, $OutputDir, $WorkDir | Out-Null

if (-not $OrderControlPath) {
    $defaultOrder = Join-Path $InputDir "Order control.xls"
    if (Test-Path -LiteralPath $defaultOrder) {
        $OrderControlPath = $defaultOrder
    }
    else {
        $candidate = Get-ChildItem -LiteralPath $InputDir -Filter "*Order*control*.xls" -File -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($candidate) { $OrderControlPath = $candidate.FullName }
    }
}

if (-not $DataPath) {
    $candidate = Get-ChildItem -LiteralPath $InputDir -Filter "Data form*.xlsx" -File -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($candidate) { $DataPath = $candidate.FullName }
}

if (-not $OrderControlPath -or -not (Test-Path -LiteralPath $OrderControlPath)) {
    throw "Order control file not found. Put Order control.xls in input or pass -OrderControlPath."
}
if (-not $DataPath -or -not (Test-Path -LiteralPath $DataPath)) {
    throw "Data file not found. Put Data form*.xlsx in input or pass -DataPath."
}

if (-not $PythonPath) {
    $bundledPython = "C:\Users\31744\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
    if (Test-Path -LiteralPath $bundledPython) {
        $PythonPath = $bundledPython
    }
    else {
        $pythonCmd = Get-Command python -ErrorAction SilentlyContinue
        if ($pythonCmd) {
            $PythonPath = $pythonCmd.Source
        }
    }
}
if (-not $PythonPath -or -not (Test-Path -LiteralPath $PythonPath)) {
    throw "Python not found. Pass -PythonPath with a python.exe path."
}

Write-Host "Order control: $OrderControlPath"
Write-Host "Data file:      $DataPath"
Write-Host "Output dir:     $OutputDir"

powershell.exe -ExecutionPolicy Bypass -File $ExtractScript -SourceXls $OrderControlPath -OutputJsonl $RawJsonl
if ($LASTEXITCODE -ne 0) {
    throw "Extract step failed with exit code $LASTEXITCODE."
}

& $PythonPath $ProcessScript `
    --raw-jsonl $RawJsonl `
    --target-xlsx $DataPath `
    --output-dir $OutputDir `
    --config $ConfigPath
if ($LASTEXITCODE -ne 0) {
    throw "Process step failed with exit code $LASTEXITCODE."
}

Write-Host ""
Write-Host "Done. Check output folder: $OutputDir"
