param([string]$Path = "samples/written-table-format.doc")

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$full = Join-Path $root $Path
$clsid = "HKCU:\Software\Classes\CLSID\{000209FF-0000-0000-C000-000000000046}\LocalServer32"
$backup = $null
if (Test-Path $clsid) { $backup = (Get-ItemProperty -Path $clsid)."(default)"; Remove-Item -Path $clsid -Force }
Remove-Item -Path "HKCU:\Software\Microsoft\Office\16.0\Word\Resiliency" -Recurse -Force -ErrorAction SilentlyContinue

$wd = $null
try {
    $wd = New-Object -ComObject Word.Application
    Write-Host ("app path: " + $wd.Path)
    $wd.Visible = $false
    $wd.DisplayAlerts = 0
    $doc = $wd.Documents.Open([string]$full, $false, $true)
    Write-Host ("tables=" + $doc.Tables.Count)
    $table = $doc.Tables.Item(1)
    Write-Host ("rows=" + $table.Rows.Count + " columns=" + $table.Columns.Count)
    foreach ($name in @("Outside","Inside")) {
        $b = if ($name -eq "Outside") { $table.Borders.Item(-1) } else { $table.Borders.Item(-2) }
        Write-Host ("  " + $name + " lineStyle=" + $b.LineStyle + " width=" + $b.LineWidth + " color=" + $b.Color)
    }
    for ($r = 1; $r -le $table.Rows.Count; $r++) {
        for ($c = 1; $c -le $table.Columns.Count; $c++) {
            $cell = $table.Cell($r, $c)
            Write-Host ("  cell " + $r + "," + $c + " text=[" + $cell.Range.Text.Trim() + "] shading=" + $cell.Shading.BackgroundPatternColor)
        }
    }
    $doc.Close(0)
} catch {
    Write-Host ("ERR " + $_.Exception.Message)
} finally {
    if ($wd) { $wd.Quit() }
    if (Test-Path $clsid) { Remove-Item -Path $clsid -Force }
    if ($backup) { New-Item -Path $clsid -Force | Out-Null; Set-ItemProperty -Path $clsid -Name '(default)' -Value $backup }
    Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force
}
