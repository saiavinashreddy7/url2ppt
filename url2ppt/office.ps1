# PowerPoint helper (called through office.py, one job at a time).
#   -Action topptx -Path old.ppt -Out new.pptx      save an old .ppt (or .pps/.pot) as .pptx (macros dropped)
#   -Action export -Path deck.pptx -Out folder       export every slide as slideNN.png (-Width pixels wide)
#   -Action pdf    -Path deck.pptx -Out deck.pdf     save the deck as PDF
# Macros never run: macro security is set to "disable all" while the file is open, then put back.
# Prints one JSON line. PowerPoint is closed again only if this script started it.
param([Parameter(Mandatory = $true)][string]$Action, [Parameter(Mandatory = $true)][string]$Path,
      [Parameter(Mandatory = $true)][string]$Out, [int]$Width = 1920)
$ErrorActionPreference = "Stop"
$wasRunning = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
$pp = New-Object -ComObject PowerPoint.Application
$security = $pp.AutomationSecurity
$pp.AutomationSecurity = 3                          # msoAutomationSecurityForceDisable: no macros
$p = $null
try {
    $p = $pp.Presentations.Open($Path, -1, 0, 0)   # read-only, no window
    if ($Action -eq "topptx") {
        $p.SaveCopyAs($Out, 24)                     # 24 = ppSaveAsOpenXMLPresentation (no macros)
        [ordered]@{ ok = $true; out = $Out } | ConvertTo-Json -Compress
    }
    elseif ($Action -eq "export") {
        New-Item -ItemType Directory -Force $Out | Out-Null
        $sw = $p.PageSetup.SlideWidth
        $sh = $p.PageSetup.SlideHeight
        $height = [int]($Width * $sh / $sw)
        $i = 0
        foreach ($s in $p.Slides) {
            $i++
            $s.Export((Join-Path $Out ("slide{0:D2}.png" -f $i)), "PNG", $Width, $height)
        }
        [ordered]@{ ok = $true; slides = $i; width = $Width; height = $height } | ConvertTo-Json -Compress
    }
    elseif ($Action -eq "pdf") {
        $p.SaveCopyAs($Out, 32)                     # 32 = ppSaveAsPDF
        [ordered]@{ ok = $true; out = $Out } | ConvertTo-Json -Compress
    }
    else { throw "Unknown action $Action" }
}
finally {
    if ($p) { $p.Close() }
    $pp.AutomationSecurity = $security
    if (-not $wasRunning) { $pp.Quit() }
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pp)
}
