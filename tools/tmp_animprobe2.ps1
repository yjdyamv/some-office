# One slide per AfterEffect value, and per TextLevelEffect value.
$ErrorActionPreference = "Stop"
$key = "HKCU:\Software\Classes\CLSID\{0009144D-0000-0000-C000-000000000046}\LocalServer32"
$old = (Get-ItemProperty -Path $key -ErrorAction SilentlyContinue)."(default)"
Remove-Item -Path $key -Force -ErrorAction SilentlyContinue
$out = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "..\samples\ms\anim3.ppt"))
$app = New-Object -ComObject PowerPoint.Application
try {
    $pres = $app.Presentations.Add(-1)
    $i = 0
    # AfterEffect 0..3, everything else fixed.
    foreach ($ae in 0, 1, 2, 3) {
        $slide = $pres.Slides.Add($i + 1, 2)
        $b = $slide.Shapes.Item(2)
        $b.TextFrame.TextRange.Text = "AE$ae one`rAE$ae two"
        $slide.Shapes.Item(1).TextFrame.TextRange.Text = "AE$ae"
        $b.AnimationSettings.EntryEffect = 1793
        $b.AnimationSettings.TextLevelEffect = 1
        $b.AnimationSettings.AfterEffect = $ae
        if ($ae -ne 0) { $b.AnimationSettings.DimColor.RGB = 255 + $ae }
        Write-Output ("after {0}: reads effect={1} level={2} after={3}" -f $ae,
            $b.AnimationSettings.EntryEffect, $b.AnimationSettings.TextLevelEffect,
            $b.AnimationSettings.AfterEffect)
        $i++
    }
    # TextLevelEffect 0..5, AfterEffect 0.
    foreach ($lv in 0, 1, 2, 3, 4, 5) {
        $slide = $pres.Slides.Add($i + 1, 2)
        $b = $slide.Shapes.Item(2)
        $b.TextFrame.TextRange.Text = "LV$lv one`rLV$lv two"
        $slide.Shapes.Item(1).TextFrame.TextRange.Text = "LV$lv"
        $b.AnimationSettings.EntryEffect = 1793
        $b.AnimationSettings.TextLevelEffect = $lv
        Write-Output ("level {0}: reads effect={1} level={2} after={3}" -f $lv,
            $b.AnimationSettings.EntryEffect, $b.AnimationSettings.TextLevelEffect,
            $b.AnimationSettings.AfterEffect)
        $i++
    }
    $pres.SaveAs($out, 1)
    Write-Output ("saved " + $out)
    $pres.Close()
} finally {
    $app.Quit()
    Start-Sleep -Milliseconds 300
    Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force
    if ($old) { New-Item -Path $key -Force | Out-Null; Set-ItemProperty -Path $key -Name "(default)" -Value $old }
}
