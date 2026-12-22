# Measures every text box of a deck with PowerPoint itself and (optionally) exports slide images.
# Called by qa.py:  powershell -File render.ps1 -Path deck.pptx [-OutDir folder] [-Width 1280]
# Prints one JSON object. Units are points. PowerPoint is closed again only if this script started it.
param([Parameter(Mandatory = $true)][string]$Path, [string]$OutDir = "", [int]$Width = 1280)
$ErrorActionPreference = "Stop"
$wasRunning = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
$pp = New-Object -ComObject PowerPoint.Application
$p = $null
try {
    $security = $pp.AutomationSecurity
    $pp.AutomationSecurity = 3                      # no macros while the deck is open
    $p = $pp.Presentations.Open($Path, -1, 0, 0)   # read-only, no window
    $sw = $p.PageSetup.SlideWidth
    $sh = $p.PageSetup.SlideHeight
    $height = [int]($Width * $sh / $sw)
    $shapes = New-Object System.Collections.ArrayList
    $i = 0
    foreach ($s in $p.Slides) {
        $i++
        if ($OutDir) { $s.Export((Join-Path $OutDir ("slide{0:D2}.png" -f $i)), "PNG", $Width, $height) }
        foreach ($x in $s.Shapes) {
            $item = [ordered]@{ slide = $i; id = $x.Id; name = $x.Name; type = $x.Type;
                left = $x.Left; top = $x.Top; width = $x.Width; height = $x.Height; has_text = $false }
            if ($x.HasTextFrame -and $x.TextFrame.HasText) {
                $tr = $x.TextFrame.TextRange
                $item.has_text = $true
                $item.text_top = $tr.BoundTop
                $item.text_left = $tr.BoundLeft
                $item.text_height = $tr.BoundHeight
                $item.text_width = $tr.BoundWidth
                $item.word_wrap = [int]$x.TextFrame.WordWrap
            }
            [void]$shapes.Add($item)
        }
    }
    [ordered]@{ slide_width = $sw; slide_height = $sh; slides = $i; shapes = $shapes } |
        ConvertTo-Json -Depth 4 -Compress
}
finally {
    if ($p) { $p.Close() }
    if ($null -ne $security) { $pp.AutomationSecurity = $security }
    if (-not $wasRunning) { $pp.Quit() }
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pp)
}
