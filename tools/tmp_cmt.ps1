param([string]$Out = "tools/cmt.xls")
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$clsid = "HKCU:\Software\Classes\CLSID\{00024500-0000-0000-C000-000000000046}\LocalServer32"
$backup = $null
if (Test-Path $clsid) { $backup = (Get-ItemProperty -Path $clsid)."(default)"; Remove-Item -Path $clsid -Force }
$xl = $null
try {
    $xl = New-Object -ComObject Excel.Application
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Cells.Item(1, 1).AddComment("default box") | Out-Null
    $c2 = $ws.Cells.Item(3, 1).AddComment("moved box")
    $c2.Shape.Left = 200; $c2.Shape.Top = 100
    $c3 = $ws.Cells.Item(5, 1).AddComment("resized box")
    $c3.Shape.Width = 160; $c3.Shape.Height = 80
    $c4 = $ws.Cells.Item(7, 1).AddComment("moved and resized")
    $c4.Shape.Left = 300; $c4.Shape.Top = 150; $c4.Shape.Width = 220; $c4.Shape.Height = 120
    $wb.SaveAs((Join-Path $root $Out), 56)
    $wb.Close($false)
    Write-Host "saved $Out"
} catch {
    Write-Host ("ERR " + $_.Exception.Message)
} finally {
    if ($xl) { $xl.Quit() }
    if (Test-Path $clsid) { Remove-Item -Path $clsid -Force }
    if ($backup) { New-Item -Path $clsid -Force | Out-Null; Set-ItemProperty -Path $clsid -Name '(default)' -Value $backup }
    Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force
}
