param([string]$Path = "samples/written-rich.xls")
# Reads the per-character fonts of "Rich" text back with Excel:
# a run only survives if Excel agrees the characters really are bold / red.
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root
$clsid = "HKCU:\Software\Classes\CLSID\{00024500-0000-0000-C000-000000000046}\LocalServer32"
$had = Test-Path $clsid
if ($had) { Remove-Item $clsid -Force }
Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force
$xl = $null
try {
  $xl = New-Object -ComObject Excel.Application
  $xl.Visible = $false
  $xl.DisplayAlerts = $false
  $wb = $xl.Workbooks.Open((Join-Path (Get-Location) $Path), 0, $true)
  $ws = $wb.Worksheets.Item(1)
  Write-Output ("sheet [" + $ws.Name + "] used=" + $ws.UsedRange.Address(0,0))
  foreach ($cell in $ws.UsedRange) {
    $text = $cell.Text
    # Per-character fonts, deduplicated: `fonts=1` means Excel sees one font,
    # i.e. the run table did not survive.
    $seen = @{}
    $lines = @()
    for ($i = 1; $i -le $text.Length; $i++) {
      $f = $cell.Characters($i, 1).Font
      # `Font.Color` is a BGR packed int; a raw print shows blue as "#c00000".
      # A theme colour (-1 or a negative index) has to be resolved through
      # `ColorIndex`; comparing the raw COM value against -1 is not enough.
      $n = [int]$f.Color
      $colour = if ($n -lt 0) {
        $idx = [int]$f.ColorIndex
        if ($idx -gt 0) { "theme(idx=$idx)" } else { "automatic" }
      } else {
        $hex = "#{0:x2}{1:x2}{2:x2}" -f ($n -band 0xFF), (($n -shr 8) -band 0xFF), (($n -shr 16) -band 0xFF)
        if ($hex -eq "#000000") { "black(brgb=$n)" } else { $hex }
      }
      $key = "$($f.Bold)|$($f.Italic)|$($f.Size)|$colour"
      $seen[$key] = 1
      $lines += ("   ch" + $i + " '" + $text.Substring($i-1,1) + "' bold=" + $f.Bold + " italic=" + $f.Italic + " size=" + $f.Size + " colour=" + $colour)
    }
    Write-Output ("cell " + $cell.Address(0,0) + " [" + $text + "] len=" + $text.Length + " fonts=" + $seen.Count)
    $lines | ForEach-Object { Write-Output $_ }
  }
  $wb.Close($false)
} finally {
  if ($xl) { $xl.Quit() }
  if ($had) { New-Item -Path $clsid -Force -Value '"C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE"' | Out-Null }
}
