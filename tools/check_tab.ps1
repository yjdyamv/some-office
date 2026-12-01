param([string]$Path = "samples/written-tabs.xls")
$ErrorActionPreference = "Stop"
$xl = $null
try {
  $xl = New-Object -ComObject Excel.Application
  $xl.Visible = $false
  $xl.DisplayAlerts = $false
  $full = Join-Path (Get-Location) $Path
  $wb = $xl.Workbooks.Open($full)
  foreach ($ws in $wb.Worksheets) {
    $c = $ws.Tab.Color
    if ($c -is [bool] -and $c -eq $false) { $txt = "no colour" }
    else { $txt = "#" + ([int64]$c).ToString("x6") }
    Write-Host ("tab " + $ws.Name + " -> " + $txt)
  }
  $wb.Close($false)
} catch { Write-Host ("ERR " + $_.Exception.Message) }
finally {
  if ($xl) { $xl.Quit() }
  Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force
}
