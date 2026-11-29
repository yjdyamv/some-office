param([string]$Path = "samples/try-ourdraw.xls")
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
    $count = 0
    foreach ($cell in $ws.UsedRange.Cells) {
        if ($cell.Comment -ne $null) {
            $count++
            $text  = $cell.Comment.Text()
            $author = $cell.Comment.Author
            $shape = $cell.Comment.Shape
            Write-Host ("comment @ " + $cell.Address(0,0) + ": author=[" + $author + "] text=[" + $text.Replace([char]10, "|") + "] shape=" + $shape.Width + "x" + $shape.Height)
        }
    }
    Write-Host ("comments=" + $count + " shapes=" + $ws.Shapes.Count)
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
