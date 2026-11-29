param([string]$Path = "samples/written-cols-unequal.doc")

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$full = Join-Path $root $Path
$clsid = "HKCU:\Software\Classes\CLSID\{000209FF-0000-0000-C000-000000000046}\LocalServer32"
$backup = $null
if (Test-Path $clsid) { $backup = (Get-ItemProperty -Path $clsid)."(default)"; Remove-Item -Path $clsid -Force }
Remove-Item -Path "HKCU:\Software\Microsoft\Office\16.0\Word\Resiliency" -Recurse -Force -ErrorAction SilentlyContinue

$wd = $null
try {
    $wd = New-Object -ComObject Word.Application
    Write-Host ("app path: " + $wd.Path)
    $wd.Visible = $false
    $wd.DisplayAlerts = 0
    $doc = $wd.Documents.Open([string]$full, $false, $true)
    Write-Host ("sections=" + $doc.Sections.Count)
    for ($s = 1; $s -le $doc.Sections.Count; $s++) {
        $section = $doc.Sections.Item($s)
        $tc = $section.PageSetup.TextColumns
        Write-Host ("section " + $s + " start=" + $section.PageSetup.SectionStart + " columns=" + $tc.Count)
        for ($i = 1; $i -le $tc.Count; $i++) {
            Write-Host ("  column " + $i + " width=" + $tc.Item($i).Width + " spaceAfter=" + $tc.Item($i).SpaceAfter)
        }
    }
    $doc.Close(0)
} catch {
    Write-Host ("ERR " + $_.Exception.Message)
} finally {
    if ($wd) { $wd.Quit() }
    if (Test-Path $clsid) { Remove-Item -Path $clsid -Force }
    if ($backup) { New-Item -Path $clsid -Force | Out-Null; Set-ItemProperty -Path $clsid -Name '(default)' -Value $backup }
    Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force
}
