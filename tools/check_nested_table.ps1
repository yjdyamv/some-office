# Read `samples/written-table-nested.doc` back with real Word and report the
# table structure: how many tables, their rows, and the nested table inside its
# cell (docs/doc.md §14.32).
param([string]$Path = "samples/written-table-nested.doc")

$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot

$clsid = "HKCU:\Software\Classes\CLSID\{000209FF-0000-0000-C000-000000000046}\LocalServer32"

$backup = $null

if (Test-Path $clsid) { $backup = (Get-ItemProperty -Path $clsid)."(default)"; Remove-Item -Path $clsid -Force }

$word = $null

try {

    $word = New-Object -ComObject Word.Application

    Write-Host ("app: " + $word.Path)

    $doc = $word.Documents.Open((Join-Path $root $Path), $false, $true)

    Write-Host ("tables: " + $doc.Tables.Count)

    $i = 0

    foreach ($t in $doc.Tables) {

        $i++

        Write-Host ("table $i rows=" + $t.Rows.Count + " cols=" + $t.Columns.Count)

        foreach ($row in $t.Rows) {

            $cells = foreach ($c in $row.Cells) { $c.Range.Text.TrimEnd([char]7, [char]13) }

            Write-Host ("  row: " + ($cells -join " | "))

        }

        foreach ($cell in $t.Range.Cells) {

            if ($cell.Tables.Count -gt 0) {

                $inner = $cell.Tables.Item(1)

                Write-Host ("  cell (" + $cell.RowIndex + "," + $cell.ColumnIndex + ") nests: rows=" + $inner.Rows.Count)

                foreach ($row in $inner.Rows) {

                    $cells = foreach ($c in $row.Cells) { $c.Range.Text.TrimEnd([char]7, [char]13) }

                    Write-Host ("    row: " + ($cells -join " | "))

                }

            }

        }

    }

    $doc.Close($false)

} catch {

    Write-Host ("ERR " + $_.Exception.Message)

} finally {

    if ($word) { $word.Quit() }

    if (Test-Path $clsid) { Remove-Item -Path $clsid -Force }

    if ($backup) { New-Item -Path $clsid -Force | Out-Null; Set-ItemProperty -Path $clsid -Name '(default)' -Value $backup }

    Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force

}
