param([string]$Out = "tools/textlink.ppt")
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
    # A shape whose text carries a hyperlink on characters 4..11 ("the guide"),
    # and one with a plain shape-level link for contrast.
    $a = $slide.Shapes.AddShape(1, 40, 120, 320, 60)
    $a.Name = "textlink"
    $a.TextFrame.TextRange.Text = "see the guide now"
    $a.TextFrame.TextRange.Characters(5, 8).ActionSettings(1).Hyperlink.Address = "https://example.com/guide"
    $b = $slide.Shapes.AddShape(1, 40, 220, 320, 60)
    $b.Name = "shapelink"
    $b.TextFrame.TextRange.Text = "whole shape"
    $b.ActionSettings(1).Hyperlink.Address = "https://example.com/shape"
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
