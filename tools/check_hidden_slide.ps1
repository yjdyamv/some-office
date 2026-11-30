# Read `samples/written-hidden-slide.ppt` back with real PowerPoint: the second
# and third slides ask for `SlideShowTransition.Hidden = -1` (msoTrue).
param([string]$Path = "samples/written-hidden-slide.ppt")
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
    Write-Host ("slides: " + $pres.Slides.Count)
    for ($i = 1; $i -le $pres.Slides.Count; $i++) {
        $slide = $pres.Slides.Item($i)
        $title = ""
        foreach ($shape in $slide.Shapes) {
            if ($shape.HasTextFrame -eq -1) { $title = $shape.TextFrame.TextRange.Text }
        }
        Write-Host ("  slide " + $i + ": hidden=" + $slide.SlideShowTransition.Hidden + " effect=" + $slide.SlideShowTransition.EntryEffect + " title=[" + $title + "]")
    }
    $pres.Close()
} catch {
    Write-Host ("ERR " + $_.Exception.Message)
} finally {
    if ($pp) { $pp.Quit() }
    if (Test-Path $clsid) { Remove-Item -Path $clsid -Force }
    if ($backup) { New-Item -Path $clsid -Force | Out-Null; Set-ItemProperty -Path $clsid -Name '(default)' -Value $backup }
    Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force
}
