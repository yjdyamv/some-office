# Check every story Word builds for a .doc written by office-doc.
# A source file is only complete when the list holds types 7 and 9 (header and
# footer): Word drops them when the CLX ends on the `ccp*` sum (docs/doc.md §14.7).
# Usage: powershell -NoProfile -ExecutionPolicy Bypass -File tools/check_stories.ps1 C:bsile.doc
$ErrorActionPreference = 'Continue'
$path = (Resolve-Path $args[0]).Path
$clsid = 'HKCU:\Software\Classes\CLSID\{000209FF-0000-0000-C000-000000000046}\LocalServer32'
$exe = '"C:\Program Files\Microsoft\Office\Root\Office16\WINWORD.EXE" /Automation'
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
    Write-Host ("FILE {0} stories={1} sections={2}" -f (Split-Path $path -Leaf), $doc.StoryRanges.Count, $doc.Sections.Count)
    foreach ($sr in $doc.StoryRanges) {
        $t = $sr.Text
        Write-Host ("  story type={0} len={1} text=[{2}]" -f $sr.StoryType, $t.Length, (($t -replace "`r", '\r') -replace "`n", '\n'))
    }
    $i = 0
    foreach ($s in $doc.Sections) {
        $i++
        foreach ($hf in @(@('header', $s.Headers), @('footer', $s.Footers))) {
            Write-Host ("  section {0} {1} count={2}" -f $i, $hf[0], $hf[1].Count)
            $j = 0
            foreach ($h in $hf[1]) {
                $j++
                Write-Host ("    idx {0} exists={1} link={2} text=[{3}] start={4} end={5}" -f $j, $h.Exists, $h.LinkToPrevious, (($h.Range.Text -replace "`r", '\r')), $h.Range.Start, $h.Range.End)
            }
        }
    }
    $doc.Close($false)
    $wd.Quit()
} catch {
    Write-Host "ERR $($_.Exception.Message)"
} finally {
    if ($backup) { Set-ItemProperty -Path $clsid -Name '(default)' -Value $backup }
    Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force
}
