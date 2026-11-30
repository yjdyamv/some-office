# Read `samples/written-hidden-sheets.xls` back with real Excel: the second
# sheet's tab should be hidden (`Visible` is -1 visible, 0 hidden, 2 very hidden).
param([string]$Path = "samples/written-hidden-sheets.xls")
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$clsid = "HKCU:\Software\Classes\CLSID\{00024500-0000-0000-C000-000000000046}\LocalServer32"
$backup = $null
if (Test-Path $clsid) { $backup = (Get-ItemProperty -Path $clsid)."(default)"; Remove-Item -Path $clsid -Force }
$xl = $null
try {
    $xl = New-Object -ComObject Excel.Application
    Write-Host ("app: " + $xl.Path)
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $wb = $xl.Workbooks.Open((Join-Path $root $Path))
    Write-Host ("sheets: " + $wb.Worksheets.Count)
    for ($i = 1; $i -le $wb.Worksheets.Count; $i++) {
        $ws = $wb.Worksheets.Item($i)
        Write-Host ("  " + $ws.Name + ": visible=" + $ws.Visible + " a1=" + $ws.Range("A1").Text)
    }
    $wb.Close($false)
} catch {
    Write-Host ("ERR " + $_.Exception.Message)
} finally {
    if ($xl) { $xl.Quit() }
    if (Test-Path $clsid) { Remove-Item -Path $clsid -Force }
    if ($backup) { New-Item -Path $clsid -Force | Out-Null; Set-ItemProperty -Path $clsid -Name '(default)' -Value $backup }
    Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force
}
