param([string]$Path = "samples/written-cf.xls")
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
    $count = $ws.Cells.FormatConditions.Count
    Write-Host ("formatConditions=" + $count)
    foreach ($r in $ws.Range("A1:B6").Cells) {
        if ($r.FormatConditions.Count -gt 0) {
            $c = $r.FormatConditions.Item(1)
            $fill = ""
            try { $fill = $c.Interior.Color } catch { $fill = "?" }
            $bold = ""
            try { $bold = $c.Font.Bold } catch { $bold = "?" }
            Write-Host ("cell " + $r.Address(0, 0) + ": type=" + $c.Type + " operator=" + $c.Operator + " formula1=[" + $c.Formula1 + "] fill=" + $fill + " bold=" + $bold)
        }
    }
    # A conditional format only shows through `DisplayFormat`, not `Interior`.
    foreach ($e in @("A1", "A2", "A5", "B2", "B5")) {
        $r = $ws.Range($e)
        Write-Host ("$e displayed: interior=" + $r.DisplayFormat.Interior.Color + " bold=" + $r.DisplayFormat.Font.Bold + " colour=" + $r.DisplayFormat.Font.Color)
    }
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
