param([string]$Path = "samples/written-chart.xls")
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$full = Join-Path $root $Path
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
    $wb = $xl.Workbooks.Open($full)
    Write-Host ("sheets=" + $wb.Worksheets.Count + " chartsheets=" + $wb.Charts.Count)
    $ws = $wb.Worksheets.Item(1)
    $n = $ws.ChartObjects().Count
    Write-Host ("chartobjects=" + $n)
    for ($i = 1; $i -le $n; $i++) {
        $co = $ws.ChartObjects().Item($i)
        $ch = $co.Chart
        $entries = ""
        $count = 0
        if ($ch.HasLegend) {
            try {
                $names = @()
                foreach ($e in $ch.Legend.LegendEntries()) { $names += $e.Name }
                $count = $ch.Legend.LegendEntries().Count
                $entries = ($names -join ",")
            } catch { $entries = "<none>" }
        }
        $scale = ""
        try {
            $ax = $ch.Axes(2)
            $scale = "axis=[" + $ax.MinimumScale + ".." + $ax.MaximumScale + "/" + $ax.MajorUnit + "]"
        } catch { $scale = "axis=<none>" }
        $pos = ""
        if ($ch.HasLegend) {
            try { $pos = " legendpos=" + $ch.Legend.Position } catch { $pos = " legendpos=<none>" }
        }
        Write-Host ("chart " + $i + ": type=" + $ch.ChartType + " hastitle=" + $ch.HasTitle + " haslegend=" + $ch.HasLegend + " legendentries=" + $count + " [" + $entries + "]" + $pos + " " + $scale)
        if ($ch.HasTitle) { Write-Host ("  title=[" + $ch.ChartTitle.Text + "]") }
        $axcat = ""
        $axval = ""
        try {
            if ($ch.Axes(1).HasTitle) { $axcat = $ch.Axes(1).AxisTitle.Text }
        } catch { $axcat = "<none>" }
        try {
            if ($ch.Axes(2).HasTitle) { $axval = $ch.Axes(2).AxisTitle.Text }
        } catch { $axval = "<none>" }
        Write-Host ("  axes: cat=[" + $axcat + "] val=[" + $axval + "]")
        try { Write-Host ("  plotarea inside=" + $ch.PlotArea.InsideWidth + "x" + $ch.PlotArea.InsideHeight + " left=" + $ch.PlotArea.Left + " top=" + $ch.PlotArea.Top) } catch { }
        $sc = $ch.SeriesCollection()
        Write-Host ("  series=" + $sc.Count)
        for ($j = 1; $j -le $sc.Count; $j++) {
            $s = $sc.Item($j)
            $vals = ""
            try {
                $v = $s.Values
                if ($v -is [System.Array]) { $vals = ($v -join ",") } else { $vals = "" + $v }
            } catch { $vals = "<none>" }
            try {
                $c = $s.XValues
                if ($c -is [System.Array]) { $cats = ($c -join ",") } else { $cats = "" + $c }
            } catch { $cats = "<none>" }
            $lbl = "labels=" + $s.HasDataLabels
            if ($s.HasDataLabels) {
                try {
                    $fmt = $s.Points(1).DataLabel.NumberFormat
                    $lbl = $lbl + " numfmt=[" + $fmt + "]"
                } catch { $lbl = $lbl + " numfmt=<none>" }
            }
            Write-Host ("  series " + $j + ": name=[" + $s.Name + "] values=[" + $vals + "] cats=[" + $cats + "] " + $lbl)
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
