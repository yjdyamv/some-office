# Read a deck back with real PowerPoint and report its slide size: the
# `PageSetup` width/height in points and the `SlideSize` enum PowerPoint
# derives from the `DocumentAtom` (docs/ppt.md §9.6.6).
param([string]$Path = "samples/written-wide.ppt")

$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot

$clsid = "HKCU:\Software\Classes\CLSID\{91493441-5A91-11CF-8700-00AA0060263B}\LocalServer32"

$backup = $null

if (Test-Path $clsid) { $backup = (Get-ItemProperty -Path $clsid)."(default)"; Remove-Item -Path $clsid -Force }

$pp = $null

try {

    $pp = New-Object -ComObject PowerPoint.Application

    Write-Host ("app: " + $pp.Path)

    $pres = $pp.Presentations.Open((Join-Path $root $Path), -1, 0, 0)

    $ps = $pres.PageSetup

    Write-Host ("{0}: slides={1} width={2} height={3} size={4}" -f $Path, $pres.Slides.Count, $ps.SlideWidth, $ps.SlideHeight, $ps.SlideSize)

    $pres.Close()

} catch {

    Write-Host ("ERR " + $_.Exception.Message)

} finally {

    if ($pp) { $pp.Quit() }

    if (Test-Path $clsid) { Remove-Item -Path $clsid -Force }

    if ($backup) { New-Item -Path $clsid -Force | Out-Null; Set-ItemProperty -Path $clsid -Name '(default)' -Value $backup }

    Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force

}
