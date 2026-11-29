param([string]$Path = "samples/written-charstyle.doc")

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
    Write-Host ("paras=" + $doc.Paragraphs.Count)
    $text = $doc.Content.Text
    $start = $text.IndexOf("style")
    if ($start -ge 0) {
        $range = $doc.Range($start, $start + 5)
        Write-Host ("run text=[" + $range.Text + "] style=[" + $range.Style.NameLocal + "] " +
            "bold=" + $range.Font.Bold + " italic=" + $range.Font.Italic + " size=" + $range.Font.Size)
    } else {
        Write-Host "could not find the word 'style'"
    }
    # The style itself should be listed as a character style.
    foreach ($s in $doc.Styles) {
        if ($s.NameLocal -eq "Emphasis2") {
            Write-Host ("style Emphasis2: type=" + $s.Type + " bold=" + $s.Font.Bold +
                " italic=" + $s.Font.Italic + " size=" + $s.Font.Size)
        }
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
