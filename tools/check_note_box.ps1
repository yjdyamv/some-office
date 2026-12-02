# Read `samples/written-note-box.xls` back with real Excel and report where
# each comment's box sits: the anchor cell, and the box's Left/Top/Width/Height
# in points (docs/xls.md §32.6).
param([string]$Path = "samples/written-note-box.xls")

$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot

$clsid = "HKCU:\Software\Classes\CLSID\{00024500-0000-0000-C000-000000000046}\LocalServer32"

$backup = $null

if (Test-Path $clsid) { $backup = (Get-ItemProperty -Path $clsid)."(default)"; Remove-Item -Path $clsid -Force }

$xl = $null

try {

    $xl = New-Object -ComObject Excel.Application

    Write-Host ("app: " + $xl.Path)

    $wb = $xl.Workbooks.Open((Join-Path $root $Path), 0, $true)

    $ws = $wb.Worksheets.Item(1)

    Write-Host ("col pt=" + [math]::Round($ws.Range("A:A").Width, 2) + " row pt=" + $ws.Rows.Item(1).RowHeight)

    foreach ($cell in $ws.UsedRange.Cells) {

        $c = $cell.Comment

        if ($c) {

            $s = $c.Shape

            Write-Host ("{0}: left={1} top={2} w={3} h={4} text=[{5}]" -f $cell.Address($false, $false), [math]::Round($s.Left, 2), [math]::Round($s.Top, 2), [math]::Round($s.Width, 2), [math]::Round($s.Height, 2), $c.Text())

        }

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
