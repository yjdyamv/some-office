param([string]$Out = "tools/cmt2.xls")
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
    # Widen column B (2) to exactly 150 points: 20 chars is close, then nudge
    # via ColumnWidth until Width (points) rounds to 150.
    $ws.Range("B:B").ColumnWidth = 20
    $w = $ws.Range("B:B").Width
    $ws.Range("B:B").ColumnWidth = $ws.Range("B:B").ColumnWidth * 150 / $w
    Write-Host ("colB pt=" + [math]::Round($ws.Range("B:B").Width, 2) + " colA pt=" + [math]::Round($ws.Range("A:A").Width, 2) + " rowH=" + $ws.Rows.Item(1).RowHeight)
    $c1 = $ws.Cells.Item(2, 2).AddComment("over wide B at left 200")
    $c1.Shape.Left = 200; $c1.Shape.Top = 40
    $c2 = $ws.Cells.Item(4, 2).AddComment("over wide B at left 500")
    $c2.Shape.Left = 500; $c2.Shape.Top = 80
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
