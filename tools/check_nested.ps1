param([string]$Path = "samples/written-table-nested.doc")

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
    $wd.Visible = $false
    $wd.DisplayAlerts = 0
    $doc = $wd.Documents.Open([string]$full, $false, $true)
    Write-Host ("tables=" + $doc.Tables.Count)
    $t = $doc.Tables.Item(1)
    Write-Host ("outer rows=" + $t.Rows.Count + " columns=" + $t.Columns.Count)
    foreach ($cell in $t.Range.Cells) {
        $text = $cell.Range.Text -replace "`r", "" -replace "`a", ""
        $inner = $cell.Tables.Count
        if ($inner -gt 0) {
            Write-Host ("  cell r=" + $cell.RowIndex + " c=" + $cell.ColumnIndex + " nested=" + $inner)
            $nt = $cell.Tables.Item(1)
            Write-Host ("    inner rows=" + $nt.Rows.Count + " columns=" + $nt.Columns.Count)
            foreach ($nc in $nt.Range.Cells) {
                $ntext = $nc.Range.Text -replace "`r", "" -replace "`a", ""
                Write-Host ("      inner r=" + $nc.RowIndex + " c=" + $nc.ColumnIndex + " text=[" + $ntext + "]")
            }
        } else {
            Write-Host ("  cell r=" + $cell.RowIndex + " c=" + $cell.ColumnIndex + " text=[" + $text + "]")
        }
    }
    $doc.Close(0)
} catch {
    Write-Host ("ERR " + $_.Exception.Message)
} finally {
    if ($wd) { $wd.Quit() }
    Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force
    if ($backup) { New-Item -Path $clsid -Force | Out-Null; Set-ItemProperty -Path $clsid -Name "(default)" -Value $backup }
}
