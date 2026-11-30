# Read back a generated .doc's table of contents with real Word:
#
#   $ powershell -ExecutionPolicy Bypass -File tools/check_toc.ps1
#   $ powershell -ExecutionPolicy Bypass -File tools/check_toc.ps1 -Path samples/written-toc.doc
#
# WPS registers itself as "Microsoft Excel/Word 16.0", so print `$app.Path` and
# make sure it says Office16 (see docs/README.md "验证写入器").
param([string]$Path = "samples/written-toc-pages.doc")
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$clsid = "HKCU:\Software\Classes\CLSID\{000209FF-0000-0000-C000-000000000046}\LocalServer32"
$backup = $null
if (Test-Path $clsid) {
    $backup = (Get-ItemProperty -Path $clsid)."(default)"
    Remove-Item -Path $clsid -Force
}
$word = $null
try {
    $word = New-Object -ComObject Word.Application
    Write-Host ("app path: " + $word.Path)
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open((Join-Path $root $Path), $false, $true)
    Write-Host ("fields=" + $doc.Fields.Count + " hyperlinks=" + $doc.Hyperlinks.Count + " paragraphs=" + $doc.Paragraphs.Count)
    for ($f = 1; $f -le $doc.Fields.Count; $f++) {
        $fld = $doc.Fields.Item($f)
        Write-Host ("field " + $f + " type=" + $fld.Type + " code=[" + ($fld.Code.Text -replace "`r", "|") + "] result=[" + ($fld.Result.Text -replace "`r", "|") + "]")
    }
    Write-Host ("content=[" + ($doc.Content.Text -replace "`r", "|") + "]")
    for ($p = 1; $p -le $doc.Paragraphs.Count; $p++) {
        $t = $doc.Paragraphs.Item($p).Range.Text -replace "`r", ""
        Write-Host ("para " + $p + " [" + $t + "]")
    }
    $n = $doc.TablesOfContents.Count
    Write-Host ("tablesofcontents=" + $n)
    for ($i = 1; $i -le $n; $i++) {
        $toc = $doc.TablesOfContents.Item($i)
        Write-Host ("toc " + $i + " entries=" + $toc.Range.Paragraphs.Count + " text=[" + ($toc.Range.Text -replace "`r", "|") + "]")
    }
    $doc.Close($false)
} catch {
    Write-Host ("ERR " + $_.Exception.Message)
} finally {
    if ($word) { $word.Quit() }
    if (Test-Path $clsid) { Remove-Item -Path $clsid -Force }
    if ($backup) {
        New-Item -Path $clsid -Force | Out-Null
        Set-ItemProperty -Path $clsid -Name '(default)' -Value $backup
    }
    Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force
}
