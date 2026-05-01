param(
    [string]$DataFormPath,
    [string]$PackingPath,
    [string]$PythonPath
)

$ErrorActionPreference = "Stop"

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$RootDir = Split-Path -Parent $ScriptDir
$OutputDir = Join-Path $RootDir "output"
$InputDir = Join-Path $RootDir "input"
$ConfigPath = Join-Path $ScriptDir "config_yp_packing.json"
$ProcessScript = Join-Path $ScriptDir "process_yp_packing.py"

New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null

if (-not $DataFormPath) {
    $candidate = Get-ChildItem -LiteralPath $OutputDir -Filter "Data form*.xlsx" -File -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -notlike "~$*" } |
        Sort-Object LastWriteTime -Descending |
        Select-Object -First 1
    if ($candidate) { $DataFormPath = $candidate.FullName }
}

if (-not $PackingPath) {
    $candidate = Get-ChildItem -LiteralPath $InputDir -Filter "YP*Packing*.xlsx" -File -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -notlike "~$*" } |
        Select-Object -First 1
    if ($candidate) { $PackingPath = $candidate.FullName }
}

if (-not $DataFormPath -or -not (Test-Path -LiteralPath $DataFormPath)) {
    throw "Completed Data form file not found. Run scripts\run.ps1 first or pass -DataFormPath."
}
if (-not $PackingPath -or -not (Test-Path -LiteralPath $PackingPath)) {
    throw "YP Packing List file not found. Put YP*Packing*.xlsx in input or pass -PackingPath."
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

Write-Host "Completed Data form: $DataFormPath"
Write-Host "YP Packing List:     $PackingPath"
Write-Host "Output dir:          $OutputDir"

& $PythonPath $ProcessScript `
    --data-form-xlsx $DataFormPath `
    --packing-xlsx $PackingPath `
    --output-dir $OutputDir `
    --config $ConfigPath
if ($LASTEXITCODE -ne 0) {
    throw "YP packing process step failed with exit code $LASTEXITCODE."
}

Write-Host ""
Write-Host "Done. Check output folder: $OutputDir"
