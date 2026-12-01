# Print each shape's AnimationSettings, so the animation atoms we write can be
# checked against what PowerPoint itself reports (docs/ppt.md §9.29).
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File tools/check_animations.ps1 samples/written-animations.ppt
param(
    [Parameter(Mandatory = $true)]
    [string]$File
)
$ErrorActionPreference = 'Stop'
$full = (Resolve-Path -LiteralPath $File).Path
$clsid = 'HKCU:\Software\Classes\CLSID\{0009144D-0000-0000-C000-000000000046}\LocalServer32'
$saved = $null
if (Test-Path $clsid) {
    $saved = (Get-ItemProperty -Path $clsid -Name '(default)').'(default)'
    Remove-Item -LiteralPath $clsid -Recurse -Force
}
$app = $null
try {
    $app = New-Object -ComObject PowerPoint.Application
    $pres = $app.Presentations.Open($full, $true, $false, $false)
    Write-Output ("file {0} slides={1}" -f (Split-Path $full -Leaf), $pres.Slides.Count)
    foreach ($slide in $pres.Slides) {
        foreach ($shape in $slide.Shapes) {
            if ($shape.HasTextFrame -ne -1) { continue }
            $a = $shape.AnimationSettings
            $dim = ''
            if ($a.AfterEffect -ne 0) { $dim = (" dim=#{0:x6}" -f $a.DimColor.RGB) }
            Write-Output ("slide {0} shape {1} [{2}] effect={3} level={4} after={5} advance={6}{7}" -f `
                $slide.SlideIndex, $shape.Id, $shape.Name, $a.EntryEffect, $a.TextLevelEffect, `
                $a.AfterEffect, $a.AdvanceTime, $dim)
        }
    }
    # The effects that are not entry effects live in the slide's timing tree.
    foreach ($slide in $pres.Slides) {
        $seq = $slide.TimeLine.MainSequence
        Write-Output ("slide {0} effects={1}" -f $slide.SlideIndex, $seq.Count)
        foreach ($effect in $seq) {
            $dur = [int]$effect.Timing.Duration
            Write-Output ("  effect type={0} exit={1} dur={2}ms shape={3}" -f `
                $effect.EffectType, $effect.Exit, $dur, $effect.Shape.Id)
        }
    }
    $pres.Close()
}
finally {
    if ($app) { $app.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
    Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force
    if ($saved) {
        New-Item -Path $clsid -Force | Out-Null
        Set-ItemProperty -Path $clsid -Name '(default)' -Value $saved
    }
}
