param(
    [Parameter(Mandatory = $true)]
    [string]$SourceXls,

    [Parameter(Mandatory = $true)]
    [string]$OutputJsonl
)

$ErrorActionPreference = "Stop"

if (-not (Test-Path -LiteralPath $SourceXls)) {
    throw "Order control file not found: $SourceXls"
}

$outputParent = Split-Path -Parent $OutputJsonl
if ($outputParent -and -not (Test-Path -LiteralPath $outputParent)) {
    New-Item -ItemType Directory -Force -Path $outputParent | Out-Null
}
if (Test-Path -LiteralPath $OutputJsonl) {
    Remove-Item -LiteralPath $OutputJsonl -Force
}

$connString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$SourceXls;Extended Properties='Excel 8.0;HDR=NO;IMEX=1;'"
$conn = New-Object System.Data.OleDb.OleDbConnection($connString)
$conn.Open()

$writer = [System.IO.StreamWriter]::new($OutputJsonl, $false, [System.Text.UTF8Encoding]::new($false))
try {
    $schema = $conn.GetOleDbSchemaTable([System.Data.OleDb.OleDbSchemaGuid]::Tables, $null)
    foreach ($sheetRow in $schema.Rows) {
        $sheetName = [string]$sheetRow.TABLE_NAME
        if ($sheetName -like "*FilterDatabase" -or $sheetName -like "*Print_Area") { continue }

        $cmd = $conn.CreateCommand()
        $cmd.CommandText = "SELECT * FROM [$sheetName]"
        $adapter = New-Object System.Data.OleDb.OleDbDataAdapter($cmd)
        $dt = New-Object System.Data.DataTable
        [void]$adapter.Fill($dt)

        for ($i = 0; $i -lt $dt.Rows.Count; $i++) {
            $cells = @()
            for ($j = 0; $j -lt $dt.Columns.Count; $j++) {
                $value = $dt.Rows[$i][$j]
                if ($null -eq $value -or $value -is [DBNull]) {
                    $cells += $null
                }
                else {
                    $cells += [string]$value
                }
            }

            $record = [ordered]@{
                sheet_name = $sheetName
                source_row = $i + 1
                cells = $cells
            }
            $writer.WriteLine(($record | ConvertTo-Json -Compress -Depth 4))
        }
    }
}
finally {
    $writer.Close()
    $conn.Close()
}

Get-Item -LiteralPath $OutputJsonl | Select-Object FullName, Length
