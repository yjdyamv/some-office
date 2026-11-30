# Ask Word itself for the wdField* table: insert one field of each type and
# read back the instruction Word writes, which is the word we have to recognise
# in `field_type_code` (crates/office-doc/src/write.rs).
param([int]$From = 1, [int]$To = 96)
$ErrorActionPreference = 'Continue'
$key = 'HKCU:\Software\Classes\CLSID\{000209FF-0000-0000-C000-000000000046}\LocalServer32'
$old = (Get-ItemProperty -Path $key -ErrorAction SilentlyContinue).'(default)'
Remove-Item -Path $key -Force -ErrorAction SilentlyContinue
Remove-Item -Path 'HKCU:\Software\Microsoft\Office\16.0\Word\Resiliency' -Recurse -Force -ErrorAction SilentlyContinue
$word = New-Object -ComObject Word.Application
try {
    $word.Visible = $false
    $word.DisplayAlerts = 0
    Write-Output ("app: " + $word.Path)
    $doc = $word.Documents.Add()
    for ($t = $From; $t -le $To; $t++) {
        try {
            $r = $doc.Content
            $r.Collapse(0)
            $f = $doc.Fields.Add($r, $t, $null, $false)
            $code = $f.Code.Text
            $type = $f.Type
            Write-Output ("type $t -> code=[" + $code.Trim() + "] reported=" + $type)
            $f.Delete() | Out-Null
        } catch {
            Write-Output ("type $t -> error: " + $_.Exception.Message)
        }
    }
    $doc.Close($false)
} finally {
    $word.Quit()
    Start-Sleep -Milliseconds 200
    Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force
    if ($old) { New-Item -Path $key -Force | Out-Null; Set-ItemProperty -Path $key -Name '(default)' -Value $old }
}
