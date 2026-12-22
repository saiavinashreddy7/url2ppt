# Test decks only PowerPoint can make (called by make_decks.py): SmartArt + comments, an old .ppt with an
# embedded Excel chart, and a password-protected deck. PowerPoint is closed again only if this script started it.
param([Parameter(Mandatory = $true)][string]$Dir)
$ErrorActionPreference = "Stop"
trap { Write-Output ("ERROR line " + $_.InvocationInfo.ScriptLineNumber + ": " + $_.Exception.Message); break }
$wasRunning = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
$pp = New-Object -ComObject PowerPoint.Application
$made = @()
try {
    # 1. features.pptx + SmartArt (a list with sub-items) + a comment
    $p = $pp.Presentations.Open((Join-Path $Dir "features.pptx"), 0, 0, -1)   # SmartArt needs a window
    $s = $p.Slides.Add($p.Slides.Count + 1, 11)          # ppLayoutTitleOnly
    $s.Shapes.Title.TextFrame.TextRange.Text = "Project phases"
    $layout = $pp.SmartArtLayouts | Where-Object { $_.Name -eq "Vertical Bullet List" } | Select-Object -First 1
    if (-not $layout) { $layout = $pp.SmartArtLayouts.Item(1) }
    $sa = $s.Shapes.AddSmartArt($layout, 80, 110, 800, 380)
    $nodes = $sa.SmartArt.AllNodes
    while ($nodes.Count -gt 0) { $nodes.Item(1).Delete() }
    foreach ($phase in @(@("Plan", @("Goals", "Budget")), @("Build", @("Code", "Test")), @("Launch", @()))) {
        $n = $sa.SmartArt.AllNodes.Add()
        $n.TextFrame2.TextRange.Text = $phase[0]
        foreach ($sub in $phase[1]) {
            $c = $n.AddNode(2)                            # msoSmartArtNodeBelow
            $c.TextFrame2.TextRange.Text = $sub
        }
    }
    $null = $p.Slides.Item(2).Comments.Add(10, 10, "Reviewer", "RV", "Check the 37 percent figure")
    $p.SaveAs((Join-Path $Dir "features_com.pptx"), 24)
    $p.Close()
    $made += "features_com.pptx"

    # 2. old .ppt with an embedded Excel chart
    $p = $pp.Presentations.Add(0)
    $s = $p.Slides.Add(1, 1)
    $s.Shapes.Title.TextFrame.TextRange.Text = "Old file"
    $s = $p.Slides.Add(2, 11)
    $s.Shapes.Title.TextFrame.TextRange.Text = "Embedded Excel chart"
    try {
        $null = $s.Shapes.AddOLEObject(60, 110, 600, 380, "Excel.Chart.8")
        $p.SaveCopyAs((Join-Path $Dir "old_chart.pptx"), 24)
        $made += "old_chart.pptx"
        $p.SaveAs((Join-Path $Dir "old_chart.ppt"), 1)    # ppSaveAsPresentation (97-2003)
        $made += "old_chart.ppt"
    } catch { $made += "old_chart.ppt skipped: $($_.Exception.Message)" }
    $p.Close()

    # 3. features.pptx saved as OpenDocument Presentation (.odp)
    $p = $pp.Presentations.Open((Join-Path $Dir "features.pptx"), 0, 0, -1)
    $p.SaveAs((Join-Path $Dir "features.odp"), 35)   # ppSaveAsOpenDocumentPresentation
    $p.Close()
    $made += "features.odp"

    # 4. password-protected
    $p = $pp.Presentations.Add(0)
    $s = $p.Slides.Add(1, 1)
    $s.Shapes.Title.TextFrame.TextRange.Text = "Secret"
    $p.Password = "test-only-123"
    $p.SaveAs((Join-Path $Dir "protected.pptx"), 24)
    $p.Close()
    $made += "protected.pptx"
}
finally {
    if (-not $wasRunning) { $pp.Quit() }
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pp)
}
"made: " + ($made -join ", ")
