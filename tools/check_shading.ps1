param([string]$Path = "samples/written-shading.doc")

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$full = Join-Path $root $Path
$clsid = "HKCU:\Software\Classes\CLSID\{000209FF-0000-0000-C000-000000000046}\LocalServer32"
$backup = $null
if (Test-Path $clsid) { $backup = (Get-ItemProperty -Path $clsid)."(default)" }
if (Test-Path $clsid) { Remove-Item -Path $clsid -Force }

$wd = $null
try {
    $wd = New-Object -ComObject Word.Application
    Write-Host ("app path: " + $wd.Path)
    $wd.Visible = $false
    $doc = $wd.Documents.Open([string]$full, $false, $true)
    for ($i = 1; $i -le $doc.Paragraphs.Count; $i++) {
        $p = $doc.Paragraphs.Item($i).Range
        if ($p.End - 1 -le $p.Start) { continue }
        # The paragraph mark carries the paragraph's own shading, so leave it out.
        $r = $doc.Range($p.Start, $p.End - 1)
        Write-Host ("{0}: text=[{1}] shading={2}" -f $i, $r.Text, $r.Shading.BackgroundPatternColor)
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
