# Which shape does an AnimationInfoAtom belong to?
$ErrorActionPreference = "Stop"
$key = "HKCU:\Software\Classes\CLSID\{0009144D-0000-0000-C000-000000000046}\LocalServer32"
$old = (Get-ItemProperty -Path $key -ErrorAction SilentlyContinue)."(default)"
Remove-Item -Path $key -Force -ErrorAction SilentlyContinue
$out = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "..\samples\ms\animw.ppt"))
$app = New-Object -ComObject PowerPoint.Application
try {
    $pres = $app.Presentations.Add(-1)
    # slide 1: only the title animates
    $s = $pres.Slides.Add(1, 2)
    $s.Shapes.Item(1).TextFrame.TextRange.Text = "ONLYTITLE"
    $s.Shapes.Item(2).TextFrame.TextRange.Text = "quiet one`rquiet two"
    $s.Shapes.Item(1).AnimationSettings.EntryEffect = 1793
    # slide 2: only the body animates
    $s = $pres.Slides.Add(2, 2)
    $s.Shapes.Item(1).TextFrame.TextRange.Text = "ONLYBODY"
    $s.Shapes.Item(2).TextFrame.TextRange.Text = "loud one`rloud two"
    $s.Shapes.Item(2).AnimationSettings.EntryEffect = 1537
    $s.Shapes.Item(2).AnimationSettings.TextLevelEffect = 2
    # slide 3: neither
    $s = $pres.Slides.Add(3, 2)
    $s.Shapes.Item(1).TextFrame.TextRange.Text = "NEITHER"
    $s.Shapes.Item(2).TextFrame.TextRange.Text = "still one`rstill two"
    $pres.SaveAs($out, 1)
    Write-Output ("saved " + $out)
    $pres.Close()
} finally {
    $app.Quit()
    Start-Sleep -Milliseconds 300
    Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force
    if ($old) { New-Item -Path $key -Force | Out-Null; Set-ItemProperty -Path $key -Name "(default)" -Value $old }
}
