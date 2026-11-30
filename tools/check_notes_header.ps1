# Check endnotes and the section header of a .doc in one Word session.
# Usage: powershell -NoProfile -ExecutionPolicy Bypass -File tools/check_notes_header.ps1 C:bsile.doc
# Both halves matter: a file whose header story never gets built still reads its
# endnotes fine, so `header: []` with a good endnote text is the bug shape
# docs/doc.md 14.7 describes.
$ErrorActionPreference = 'Continue'
$path = (Resolve-Path $args[0]).Path
$clsid = 'HKCU:\Software\Classes\CLSID\{000209FF-0000-0000-C000-000000000046}\LocalServer32'
$exe = '"C:\Program Files\Microsoft Office\Root\Office16\WINWORD.EXE" /Automation'
$backup = $null
if (Test-Path $clsid) { $backup = (Get-ItemProperty $clsid).'(default)' }
New-Item -Path $clsid -Force | Out-Null
Set-ItemProperty -Path $clsid -Name '(default)' -Value $exe
try {
    Remove-Item -Path 'HKCU:\Software\Microsoft\Office\16.0\Word\Resiliency' -Recurse -Force -ErrorAction SilentlyContinue
    $wd = New-Object -ComObject Word.Application
    $wd.Visible = $false
    $wd.DisplayAlerts = 0
    $doc = $wd.Documents.Open($path, $false, $true)
    Write-Host ("footnotes={0} endnotes={1}" -f $doc.Footnotes.Count, $doc.Endnotes.Count)
    foreach ($e in $doc.Endnotes) { Write-Host ("  endnote: ref=[{0}] text=[{1}]" -f ($e.Reference.Text -replace "`r",'\r'), ($e.Range.Text -replace "`r",'\r')) }
    Write-Host ("header: [{0}]" -f ($doc.Sections.Item(1).Headers.Item(1).Range.Text -replace "`r",'\r'))
    $doc.Close($false)
    $wd.Quit()
} catch { Write-Host "ERR $($_.Exception.Message)" }
finally {
    if ($backup) { Set-ItemProperty -Path $clsid -Name '(default)' -Value $backup }
    Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force
}
