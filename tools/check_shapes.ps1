# Read `samples/written-shapes.ppt` back with real PowerPoint and report the

# auto shapes: type, preset geometry, position and fill colour.

param([string]$Path = "samples/written-shapes.ppt")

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

        Write-Host ("slide " + $slide.SlideIndex + ": shapes=" + $slide.Shapes.Count)

        foreach ($shape in $slide.Shapes) {

            $line = "  [" + $shape.Name + "] type=" + $shape.Type

            if ($shape.Type -eq 1) { $line += " auto=" + $shape.AutoShapeType }

            $line += " l=" + [math]::Round($shape.Left, 1) + " t=" + [math]::Round($shape.Top, 1)

            $line += " w=" + [math]::Round($shape.Width, 1) + " h=" + [math]::Round($shape.Height, 1)

            if ($shape.Type -eq 1) {

                $line += " fill=" + $shape.Fill.ForeColor.RGB + " filltype=" + $shape.Fill.Type

                $line += " line=" + $shape.Line.ForeColor.RGB + " weight=" + [math]::Round($shape.Line.Weight, 2)

                $line += " dash=" + $shape.Line.DashStyle + " visible=" + $shape.Line.Visible

                $line += " fillvis=" + $shape.Fill.Visible + " shvis=" + $shape.Shadow.Visible + " shx=" + [math]::Round($shape.Shadow.OffsetX, 2) + " shy=" + [math]::Round($shape.Shadow.OffsetY, 2) + " shtype=" + $shape.Shadow.Type + " rot=" + [math]::Round($shape.Rotation, 1) + " flipH=" + $shape.HorizontalFlip + " flipV=" + $shape.VerticalFlip

                if ($shape.HasTextFrame -and $shape.TextFrame.HasText) {

                    $tf = $shape.TextFrame.TextRange

                    $line += " text=[" + $tf.Text + "] size=" + $tf.Font.Size

                }

            }

            Write-Host $line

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

