param([string]$Path = "samples/written-frames.doc")

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$full = Join-Path $root $Path
$clsid = "HKCU:\Software\Classes\CLSID\{000209FF-0000-0000-C000-000000000046}\LocalServer32"
$backup = $null
if (Test-Path $clsid) { $backup = (Get-ItemProperty -Path $clsid)."(default)" }
if (Test-Path $clsid) { Remove-Item -Path $clsid -Force }
Remove-Item -Path "HKCU:\Software\Microsoft\Office\16.0\Word\Resiliency" -Recurse -Force -ErrorAction SilentlyContinue

$wd = $null
try {
    $wd = New-Object -ComObject Word.Application
    Write-Host ("app path: " + $wd.Path)
    $wd.Visible = $false
    $wd.DisplayAlerts = 0
    $doc = $wd.Documents.Open([string]$full, $false, $true)
    $paras = $doc.Paragraphs
    for ($i = 1; $i -le $paras.Count; $i++) {
        $f = $paras.Item($i).Range.ParagraphFormat
        $shd = $f.Shading
        $b = $f.Borders
        Write-Host ("para " + $i + " shading=0x" + $shd.BackgroundPatternColor.ToString("X6") + "/0x" + $shd.ForegroundPatternColor.ToString("X6"))
        Write-Host ("  top style=" + $b.Item(-1).LineStyle + " width=" + $b.Item(-1).LineWidth + " colour=0x" + $b.Item(-1).Color.ToString("X6"))
        Write-Host ("  left style=" + $b.Item(-2).LineStyle + " width=" + $b.Item(-2).LineWidth + " colour=0x" + $b.Item(-2).Color.ToString("X6"))
        Write-Host ("  bottom style=" + $b.Item(-3).LineStyle + " width=" + $b.Item(-3).LineWidth + " colour=0x" + $b.Item(-3).Color.ToString("X6"))
        Write-Host ("  right style=" + $b.Item(-4).LineStyle + " width=" + $b.Item(-4).LineWidth + " colour=0x" + $b.Item(-4).Color.ToString("X6"))
    }
    $doc.Close(0)
} catch {
    Write-Host ("ERR " + $_.Exception.Message)
} finally {
    if ($wd) { $wd.Quit() }
    if (Test-Path $clsid) { Remove-Item -Path $clsid -Force }
    if ($backup) {
        New-Item -Path $clsid -Force | Out-Null
        Set-ItemProperty -Path $clsid -Name '(default)' -Value $backup
    }
    Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force
}
