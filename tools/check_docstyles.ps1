# Report the paragraph styles Word applied to a document.
#
# A user-level CLSID override makes COM start WPS, which claims to be Word, so
# the override is removed for the run and put back afterwards.
param([string]$Path = "samples/written-styles.doc")
$ErrorActionPreference = "Stop"
$key = "HKCU:\Software\Classes\CLSID\{000209FF-0000-0000-C000-000000000046}\LocalServer32"
$old = (Get-ItemProperty -Path $key -ErrorAction SilentlyContinue)."(default)"
Remove-Item -Path $key -Force -ErrorAction SilentlyContinue
Remove-Item -Path "HKCU:\Software\Microsoft\Office\16.0\Word\Resiliency" -Recurse -Force -ErrorAction SilentlyContinue
$wd = $null
try {
    $full = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "..\$Path"))
    $wd = New-Object -ComObject Word.Application
    $wd.Visible = $false
    $wd.DisplayAlerts = 0
    Write-Output ("app path: " + $wd.Path)
    $doc = $wd.Documents.Open($full, $false, $true)
    Write-Output ("paras=" + $doc.Paragraphs.Count)
    foreach ($p in $doc.Paragraphs) {
        $r = $p.Range
        $text = $r.Text -replace "[\r\n\a]", ""
        Write-Output ("  style=[{0}] outline={1} bold={2} size={3} text=[{4}]" -f $r.Style.NameLocal, $p.OutlineLevel, $r.Font.Bold, $r.Font.Size, $text)
    }
    $doc.Close($false)
}
catch {
    Write-Output ("ERR " + $_.Exception.Message)
}
finally {
    if ($wd) { $wd.Quit() }
    Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force
    if ($old) {
        New-Item -Path $key -Force | Out-Null
        Set-ItemProperty -Path $key -Name '(default)' -Value $old
    }
}