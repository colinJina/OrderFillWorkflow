param(
    [string]$OrderControlPath,
    [string]$DataPath,
    [string]$InvoicePath,
    [string]$PythonPath
)

$ErrorActionPreference = "Stop"

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$RootDir = Split-Path -Parent $ScriptDir
$InputDir = Join-Path $RootDir "input"
$OutputDir = Join-Path $RootDir "output"
$WorkDir = Join-Path $RootDir "work"
$ConfigPath = Join-Path $ScriptDir "config_yp_invoice.json"
$ExtractScript = Join-Path $ScriptDir "extract_order_control_raw.ps1"
$ProcessScript = Join-Path $ScriptDir "process_yp_invoice.py"
$RawJsonl = Join-Path $WorkDir "yp_invoice_order_control_raw_rows.jsonl"
$OrderControlExtractCopy = Join-Path $WorkDir "yp_invoice_order_control_source_copy.xls"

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

if (-not $InvoicePath) {
    $candidate = Get-ChildItem -LiteralPath $InputDir -Filter "YP*.xlsx" -File -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($candidate) { $InvoicePath = $candidate.FullName }
}

if (-not $OrderControlPath -or -not (Test-Path -LiteralPath $OrderControlPath)) {
    throw "Order control file not found. Put Order control.xls in input or pass -OrderControlPath."
}
if (-not $DataPath -or -not (Test-Path -LiteralPath $DataPath)) {
    throw "Data form file not found. Put Data form*.xlsx in input or pass -DataPath."
}
if (-not $InvoicePath -or -not (Test-Path -LiteralPath $InvoicePath)) {
    throw "YP invoice file not found. Put YP*.xlsx in input or pass -InvoicePath."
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
Write-Host "Data form:     $DataPath"
Write-Host "YP invoice:    $InvoicePath"
Write-Host "Output dir:    $OutputDir"

Copy-Item -LiteralPath $OrderControlPath -Destination $OrderControlExtractCopy -Force
powershell.exe -ExecutionPolicy Bypass -File $ExtractScript -SourceXls $OrderControlExtractCopy -OutputJsonl $RawJsonl
if ($LASTEXITCODE -ne 0) {
    throw "Extract step failed with exit code $LASTEXITCODE."
}

& $PythonPath $ProcessScript `
    --raw-jsonl $RawJsonl `
    --data-form-xlsx $DataPath `
    --invoice-xlsx $InvoicePath `
    --output-dir $OutputDir `
    --config $ConfigPath
if ($LASTEXITCODE -ne 0) {
    throw "YP invoice process step failed with exit code $LASTEXITCODE."
}

Write-Host ""
Write-Host "Done. Check output folder: $OutputDir"
