param([string]$Path)
$ErrorActionPreference = "Continue"
$root = Split-Path -Parent $PSScriptRoot
$full = Join-Path $root $Path
$clsid = "HKCU:\Software\Classes\CLSID\{0009144D-0000-0000-C000-000000000046}\LocalServer32"
$backup = $null
if (Test-Path $clsid) { $backup = (Get-ItemProperty -Path $clsid)."(default)"; Remove-Item -Path $clsid -Force }
$pp = $null
try {
    $pp = New-Object -ComObject PowerPoint.Application
    $pres = $pp.Presentations.Open($full, 1, 0, 0)
    for ($i = 1; $i -le $pres.Slides.Count; $i++) {
        $np = $pres.Slides.Item($i).NotesPage
        Write-Host ("slide " + $i + " notesShapes=" + $np.Shapes.Count)
        for ($j = 1; $j -le $np.Shapes.Count; $j++) {
            $s = $np.Shapes.Item($j)
            $ph = "-"
            try { $ph = $s.PlaceholderFormat.Type } catch {}
            $t = ""
            try { if ($s.HasTextFrame -eq -1) { if ($s.TextFrame.HasText -eq -1) { $t = $s.TextFrame.TextRange.Text } } } catch {}
            Write-Host ("  shape " + $j + " name=[" + $s.Name + "] type=" + $s.Type + " ph=" + $ph + " l=" + [int]$s.Left + " t=" + [int]$s.Top + " w=" + [int]$s.Width + " h=" + [int]$s.Height + " text=[" + $t + "]")
        }
    }
    $pres.Close()
} catch {
    Write-Host ("ERR " + $_.Exception.Message)
} finally {
    if ($pp) { $pp.Quit() }
    Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force
    if ($backup) { New-Item -Path $clsid -Force | Out-Null; Set-ItemProperty -Path $clsid -Value $backup }
}
