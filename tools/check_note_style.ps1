param([string]$Path = "samples/written-note-style.xls")
# Read a .xls back in Excel and print, per character, the face a comment box
# draws it in -- the state of `.xls` comment styling (`docs/xls.md` 32.5).
$ErrorActionPreference = "Stop"
$clsid = "HKCU:\Software\Classes\CLSID\{00024500-0000-0000-C000-000000000046}\LocalServer32"
$backup = $null
if (Test-Path $clsid) {
    $backup = (Get-ItemProperty -Path $clsid)."(default)"
    Remove-Item -Path $clsid -Force
}
$xl = $null
try {
    $xl = New-Object -ComObject Excel.Application
    Write-Host ("app path: " + $xl.Path)
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $full = (Resolve-Path $Path).Path
    $wb = $xl.Workbooks.Open($full)
    $ws = $wb.Worksheets.Item(1)
    foreach ($cell in $ws.UsedRange.Cells) {
        if ($cell.Comment -eq $null) { continue }
        $text = $cell.Comment.Text()
        Write-Host ("comment @ " + $cell.Address(0,0) + " author=[" + $cell.Comment.Author + "] len=" + $text.Length)
        $tf = $cell.Comment.Shape.TextFrame
        $n = [int]$text.Length
        for ($i = 1; $i -le $n; $i++) {
            $f = $tf.Characters($i, 1).Font
            $c = [int64]$f.Color
            $col = if ($c -lt 0) { "auto" } else { "#" + $c.ToString("x6") }
            $ch = $text.Substring($i - 1, 1).Replace([char]10, "|")
            Write-Host ("  ch" + $i + " '" + $ch + "' bold=" + $f.Bold + " italic=" + $f.Italic + " size=" + $f.Size + " colour=" + $col + " name=" + $f.Name)
        }
    }
    $wb.Close($false)
} catch {
    Write-Host ("ERR " + $_.Exception.Message)
} finally {
    if ($xl) { $xl.Quit() }
    if (Test-Path $clsid) { Remove-Item -Path $clsid -Force }
    if ($backup) {
        New-Item -Path $clsid -Force | Out-Null
        Set-ItemProperty -Path $clsid -Name '(default)' -Value $backup
    }
    Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force
}
