param([string]$Path = "samples/written-grouped.xls")
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$full = Join-Path $root $Path
$clsid = "HKCU:\Software\Classes\CLSID\{00024500-0000-0000-C000-000000000046}\LocalServer32"
$backup = $null
if (Test-Path $clsid) {
    $backup = (Get-ItemProperty -Path $clsid)."(default)"
    Remove-Item -Path $clsid -Force
}
$xl = $null
try {
    $xl = New-Object -ComObject Excel.Application
    Write-Host ("app path: " + $xl.Path)
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $wb = $xl.Workbooks.Open($full)
    $ws = $wb.Worksheets.Item(1)
    foreach ($r in 1..6) {
        $row = $ws.Rows($r)
        Write-Host ("row " + $r + ": level=" + $row.OutlineLevel + " hidden=" + $row.Hidden)
    }
    foreach ($c in 1..4) {
        $col = $ws.Columns($c)
        Write-Host ("col " + $c + ": level=" + $col.OutlineLevel + " hidden=" + $col.Hidden)
    }
    Write-Host ("summaryBelow=" + $ws.Outline.SummaryRow + " summaryRight=" + $ws.Outline.SummaryColumn)
    $wb.Close($false)
} catch {
    Write-Host ("ERR " + $_.Exception.Message)
} finally {
    if ($xl) { $xl.Quit() }
    if (Test-Path $clsid) { Remove-Item -Path $clsid -Force }
    if ($backup) {
        New-Item -Path $clsid -Force | Out-Null
        Set-ItemProperty -Path $clsid -Name '(default)' -Value $backup
    }
    Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force
}
