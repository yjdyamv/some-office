# Read `samples/written-actions.ppt` back with real PowerPoint and report the
# click actions: the `ActionSettings(ppMouseClick)` action code and hyperlink
# address of every shape (docs/ppt.md §9.31).
param([string]$Path = "samples/written-actions.ppt")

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

    foreach ($slide in $pres.Slides) {

        Write-Host ("slide " + $slide.SlideIndex + ": shapes=" + $slide.Shapes.Count)

        foreach ($shape in $slide.Shapes) {

            $as = $shape.ActionSettings(1)

            $addr = ""

            try { if ($as.Hyperlink.Address) { $addr = $as.Hyperlink.Address } } catch {}

            Write-Host ("  [" + $shape.Name + "] action=" + $as.Action + " addr=[" + $addr + "]")

        }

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
