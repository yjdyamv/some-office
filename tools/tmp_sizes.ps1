param([string]$Prefix = "tools/sz")
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$clsid = "HKCU:\Software\Classes\CLSID\{91493441-5A91-11CF-8700-00AA0060263B}\LocalServer32"
$backup = $null
if (Test-Path $clsid) { $backup = (Get-ItemProperty -Path $clsid)."(default)"; Remove-Item -Path $clsid -Force }
$pp = $null
try {
    $pp = New-Object -ComObject PowerPoint.Application
    foreach ($t in @(1,2,3,5,6,7,15)) {
        $pres = $pp.Presentations.Add()
        try {
            $pres.PageSetup.SlideSize = $t
            $pres.Slides.Add(1, 12).Shapes.AddShape(1, 40, 40, 120, 60).Name = "mark"
            $out = $Prefix + $t + ".ppt"
            $pres.SaveAs((Join-Path $root $out), 1)
            $ps = $pres.PageSetup
            Write-Host ("type {0} -> {1}: w={2} h={3} size={4}" -f $t, $out, $ps.SlideWidth, $ps.SlideHeight, $ps.SlideSize)
        } finally { $pres.Close() }
    }
} catch {
    Write-Host ("ERR " + $_.Exception.Message)
} finally {
    if ($pp) { $pp.Quit() }
    if (Test-Path $clsid) { Remove-Item -Path $clsid -Force }
    if ($backup) { New-Item -Path $clsid -Force | Out-Null; Set-ItemProperty -Path $clsid -Name '(default)' -Value $backup }
    Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force
}
