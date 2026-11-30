# Builds a donor workbook whose chart series carry their own numbers instead of
# pointing at cells: `Series.Values = Array(...)` makes Excel write the trailing
# DataFormat group (`docs/xls.md` §33.14). With an empty -Cats the series gets no
# categories at all, which is the shape that proves Excel needs the `SIIndex`
# category marker even when there is nothing to cache.
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File tools/array-chart.ps1
#   powershell ... -File tools/array-chart.ps1 -Out tools/probe-nocat.xls -Cats ""
param(
    [string]$Out = "samples/ms/chart-array.xls",
    [string]$Vals = "5,15,25,35",
    [string]$Cats = "alpha,beta,gamma,delta",
    [string]$Title = "INLINE-ARRAY",
    [string]$Name = "Inline",
    [int]$Type = 51
)
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$full = Join-Path $root $Out
$clsid = "HKCU:\Software\Classes\CLSID\{00024500-0000-0000-C000-000000000046}\LocalServer32"
$backup = $null
if (Test-Path $clsid) { $backup = (Get-ItemProperty -Path $clsid)."(default)"; Remove-Item -Path $clsid -Force }
$xl = $null
try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $co = $ws.ChartObjects().Add(200, 40, 320, 200)
    $ch = $co.Chart
    $ch.ChartType = $Type
    $s = $ch.SeriesCollection().NewSeries()
    $s.Values = [object[]]($Vals.Split(",") | ForEach-Object { [double]$_ })
    if ($Cats) { $s.XValues = [object[]]($Cats.Split(",")) }
    $s.Name = $Name
    $ch.HasTitle = $true
    $ch.ChartTitle.Text = $Title
    $wb.SaveAs($full, -4143)
    Write-Output ("values=" + (($ch.SeriesCollection().Item(1).Values) -join ","))
    Write-Output ("cats=" + (($ch.SeriesCollection().Item(1).XValues | ForEach-Object { $_ }) -join ","))
    $wb.Close($false)
}
finally {
    if ($xl) { $xl.Quit() }
    if (Test-Path $clsid) { Remove-Item -Path $clsid -Force }
    if ($backup) { New-Item -Path $clsid -Force | Out-Null; Set-ItemProperty -Path $clsid -Name '(default)' -Value $backup }
    Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force
}
