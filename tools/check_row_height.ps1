# Read back the row heights of a table with real Word.
#
# `samples/written-table-height.doc` asks for row 2 = 40 points "exactly" and
# row 3 = 25 points "at least"; Word reports them as `height=40 rule=2` and
# `height=25 rule=1` (0 = auto, 1 = at least, 2 = exactly).
$ErrorActionPreference = "Stop"
$path = (Resolve-Path $args[0]).Path
$w = New-Object -ComObject Word.Application
$w.Visible = $false
try {
    Write-Host ("app: " + $w.Name)
    $doc = $w.Documents.Open($path, $false, $true)
    $t = $doc.Tables.Item(1)
    for ($r = 1; $r -le $t.Rows.Count; $r++) {
        Write-Host ("row " + $r + " height=" + $t.Rows.Item($r).Height + " rule=" + $t.Rows.Item($r).HeightRule)
    }
    $doc.Close($false)
} finally {
    $w.Quit()
    Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force
}
