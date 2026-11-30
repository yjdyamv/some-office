# Read back the fields of a .doc our writer produced and print Word's own
# `Field.Type` for each, which is how `field_type_code`
# (crates/office-doc/src/write.rs) was measured (`docs/doc.md` §14.14.2).
#
#   $ powershell -ExecutionPolicy Bypass -File tools/check_fieldtypes.ps1 tools/ftypes.doc
param([string]$Path = "tools/ftypes.doc")
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$clsid = 'HKCU:\Software\Classes\CLSID\{000209FF-0000-0000-C000-000000000046}\LocalServer32'
$old = (Get-ItemProperty -Path $clsid -ErrorAction SilentlyContinue).'(default)'
Remove-Item -Path $clsid -Force -ErrorAction SilentlyContinue
Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force
try {
    Remove-Item -Path 'HKCU:\Software\Microsoft\Office\16.0\Word\Resiliency' -Recurse -Force -ErrorAction SilentlyContinue
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    Write-Output ("app path: " + $word.Path)
    if ([System.IO.Path]::IsPathRooted($Path)) { $full = $Path } else { $full = Join-Path $root $Path }
    $doc = $word.Documents.Open($full, $false, $true)
    $fields = $doc.Fields
    Write-Output ("fields=" + $fields.Count + " paragraphs=" + $doc.Paragraphs.Count)
    for ($i = 1; $i -le $fields.Count; $i++) {
        $f = $fields.Item($i)
        Write-Output ("  type=" + $f.Type + " code=[" + $f.Code.Text.Trim() + "] result=[" + $f.Result.Text + "]")
    }
    $doc.Close($false)
} finally {
    Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force
    Start-Sleep -Milliseconds 200
    if ($old) { New-Item -Path $clsid -Force | Out-Null; Set-ItemProperty -Path $clsid -Name '(default)' -Value $old }
}
