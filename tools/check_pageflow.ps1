param([string]$Path = "samples/written-pageflow.doc")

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
    Write-Host ("paras=" + $doc.Paragraphs.Count)
    foreach ($p in $doc.Paragraphs) {
        $f = $p.Format
        $text = $p.Range.Text -replace "`r", "" -replace "`a", ""
        Write-Host ("  [" + $text + "] style=" + $p.Range.Style.NameLocal + " outline=" + $p.OutlineLevel + " keepNext=" + $f.KeepWithNext + " keepTogether=" + $f.KeepTogether + " pageBreakBefore=" + $f.PageBreakBefore)
    }
    Write-Host ("tablesOfContents=" + $doc.TablesOfContents.Count)
    if ($doc.TablesOfContents.Count -gt 0) {
        $toc = $doc.TablesOfContents.Item(1)
        Write-Host ("  toc before update=[" + ($toc.Range.Text -replace "`r", "|" -replace "`t", " -> ") + "]")
        $doc.Fields.Update() | Out-Null
        $toc.Update()
        Write-Host ("  toc after update=[" + ($toc.Range.Text -replace "`r", "|" -replace "`t", " -> ") + "]")
        Write-Host ("  toc entries=" + $toc.Range.Paragraphs.Count)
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
