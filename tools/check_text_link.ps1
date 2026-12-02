# Read `samples/written-text-links.ppt` back with real PowerPoint and report
# which characters of each shape's text carry a hyperlink: the characters are
# grouped into runs of "linked to <url>" / "-" (docs/ppt.md §9.31.1).
param([string]$Path = "samples/written-text-links.ppt")

$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot

$clsid = "HKCU:\Software\Classes\CLSID\{91493441-5A91-11CF-8700-00AA0060263B}\LocalServer32"

$backup = $null

if (Test-Path $clsid) { $backup = (Get-ItemProperty -Path $clsid)."(default)"; Remove-Item -Path $clsid -Force }

$pp = $null

try {

    $pp = New-Object -ComObject PowerPoint.Application

    Write-Host ("app: " + $pp.Path)

    $pres = $pp.Presentations.Open((Join-Path $root $Path), -1, 0, 0)

    Write-Host ("slides: " + $pres.Slides.Count)

    foreach ($slide in $pres.Slides) {

        foreach ($shape in $slide.Shapes) {

            if (-not $shape.HasTextFrame -or -not $shape.TextFrame.HasText) { continue }

            $tr = $shape.TextFrame.TextRange

            $groups = @()

            for ($i = 1; $i -le $tr.Text.Length; $i++) {

                $addr = ""

                try { $addr = $tr.Characters($i, 1).ActionSettings(1).Hyperlink.Address } catch {}

                if ($addr) { $addr = "linked to $addr" } else { $addr = "-" }

                if ($groups.Count -gt 0 -and $groups[$groups.Count - 1][1] -eq $addr) {

                    $groups[$groups.Count - 1][0] += $tr.Text[$i - 1]

                } else {

                    $groups += ,@([string]$tr.Text[$i - 1], $addr)

                }

            }

            $parts = $groups | ForEach-Object { "[" + $_[0] + "] " + $_[1] }

            Write-Host ("[" + $shape.Name + "] text=[" + $tr.Text.TrimEnd([char]13) + "]")

            $parts | ForEach-Object { Write-Host ("    " + $_) }

        }

    }

    $pres.Close()

} catch {

    Write-Host ("ERR " + $_.Exception.Message)

} finally {

    if ($pp) { $pp.Quit() }

    if (Test-Path $clsid) { Remove-Item -Path $clsid -Force }

    if ($backup) { New-Item -Path $clsid -Force | Out-Null; Set-ItemProperty -Path $clsid -Name '(default)' -Value $backup }

    Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force

}
