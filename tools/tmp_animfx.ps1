# One slide per legacy EntryEffect, so the animEffect byte can be attributed.
$ErrorActionPreference = "Stop"
$key = "HKCU:\Software\Classes\CLSID\{0009144D-0000-0000-C000-000000000046}\LocalServer32"
$old = (Get-ItemProperty -Path $key -ErrorAction SilentlyContinue)."(default)"
Remove-Item -Path $key -Force -ErrorAction SilentlyContinue
$out = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "..\samples\ms\animfx.ppt"))
$fx = @(770, 1026, 1282, 1283, 1284, 1285, 2049, 2050, 2051, 2052, 2306, 2818, 2819, 2820, 3074, 3330, 3586, 3587, 3588)
$app = New-Object -ComObject PowerPoint.Application
try {
    $pres = $app.Presentations.Add(-1)
    $i = 0
    foreach ($e in $fx) {
        $slide = $pres.Slides.Add($i + 1, 2)
        $b = $slide.Shapes.Item(2)
        $b.TextFrame.TextRange.Text = "FX$e one`rFX$e two"
        $slide.Shapes.Item(1).TextFrame.TextRange.Text = "FX$e"
        try {
            $b.AnimationSettings.EntryEffect = $e
            Write-Output ("fx {0}: reads effect={1}" -f $e, $b.AnimationSettings.EntryEffect)
        } catch {
            Write-Output ("fx {0}: rejected" -f $e)
        }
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
