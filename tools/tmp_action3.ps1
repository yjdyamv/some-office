param([string]$Out = "samples/ms/action.ppt")
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$clsid = "HKCU:\Software\Classes\CLSID\{91493441-5A91-11CF-8700-00AA0060263B}\LocalServer32"
$backup = $null
if (Test-Path $clsid) { $backup = (Get-ItemProperty -Path $clsid)."(default)"; Remove-Item -Path $clsid -Force }
$pp = $null
try {
    $pp = New-Object -ComObject PowerPoint.Application
    $pres = $pp.Presentations.Add()
    $slide = $pres.Slides.Add(1, 12)
    $a = $slide.Shapes.AddShape(1, 40, 120, 180, 60); $a.Name = "link"
    $a.ActionSettings(1).Hyperlink.Address = "https://example.com/donor"
    $b = $slide.Shapes.AddShape(9, 260, 120, 180, 60); $b.Name = "next"
    $b.ActionSettings(1).Action = 1
    $pres.SaveAs((Join-Path $root $Out), 1)
    $pres.Close()
    Write-Host "saved $Out"
} catch {
    Write-Host ("ERR " + $_.Exception.Message)
} finally {
    if ($pp) { $pp.Quit() }
    if (Test-Path $clsid) { Remove-Item -Path $clsid -Force }
    if ($backup) { New-Item -Path $clsid -Force | Out-Null; Set-ItemProperty -Path $clsid -Name '(default)' -Value $backup }
    Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force
}
