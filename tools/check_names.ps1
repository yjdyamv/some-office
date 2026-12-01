param([string]$Path = "samples/written-names.xls")
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root
$clsid = "HKCU:\Software\Classes\CLSID\{00024500-0000-0000-C000-000000000046}\LocalServer32"
$had = Test-Path $clsid
if ($had) { Remove-Item $clsid -Force }
$xl = $null
try {
  $xl = New-Object -ComObject Excel.Application
  $xl.Visible = $false
  $xl.DisplayAlerts = $false
  $wb = $xl.Workbooks.Open((Join-Path (Get-Location) $Path), 0, $true)
  Write-Output ("names=" + $wb.Names.Count + " sheets=" + $wb.Worksheets.Count)
  foreach ($n in $wb.Names) {
    Write-Output ("  name=[" + $n.Name + "] refers=[" + $n.RefersTo + "] visible=" + $n.Visible)
  }
  foreach ($ws in $wb.Worksheets) {
    Write-Output ("sheet [" + $ws.Name + "] A1..A3=[" + $ws.Range("A1").Value2 + "," + $ws.Range("A2").Value2 + "," + $ws.Range("A3").Value2 + "]")
  }
  $wb.Close($false)
} finally {
  if ($xl) { $xl.Quit() }
  if ($had) { New-Item -Path $clsid -Force -Value '"C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE"' | Out-Null }
}
