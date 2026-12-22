# Word helper (called through office.py, one Office job at a time).
#   -Action save -Path old.doc -Out new.docx [-Format docx]   save a .doc/.rtf/.odt (or a strict .docx) as .docx
#   -Action save -Path in.docx -Out out.doc -Format doc        save as .doc (or rtf, odt: used to build test fixtures)
#   -Password secret                                           encrypt what is saved (test fixtures only)
# Macros never run: macro security is set to "disable all" while the file is open, then put back.
# No dialog can block it: alerts are off, and a dummy password is passed when opening, so a password-protected
# file fails with an error ({"ok": false, "error": "password"}) instead of showing a password prompt.
# Prints one JSON line. Word is closed again only if nothing else is open in it.
param([Parameter(Mandatory = $true)][string]$Action, [Parameter(Mandatory = $true)][string]$Path,
      [Parameter(Mandatory = $true)][string]$Out, [string]$Format = "docx", [string]$Password = "")
$ErrorActionPreference = "Stop"
function Invoke-Com($obj, $name, $argList) {
    # Word's methods take by-reference arguments, which PowerShell won't pass positionally: late-bind instead
    $obj.GetType().InvokeMember($name, [Reflection.BindingFlags]::InvokeMethod, $null, $obj, $argList)
}
$wd = New-Object -ComObject Word.Application
$alerts = $wd.DisplayAlerts
$security = $wd.AutomationSecurity
$wd.DisplayAlerts = 0                                # wdAlertsNone
$wd.AutomationSecurity = 3                           # msoAutomationSecurityForceDisable: no macros
$d = $null
try {
    if ($Action -ne "save") { throw "Unknown action $Action" }
    try {
        # Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, PasswordDocument, PasswordTemplate)
        $d = Invoke-Com $wd.Documents "Open" @($Path, $false, $true, $false, "url2ppt-no-password",
                                                "url2ppt-no-password")
    }
    catch {
        if ($_.Exception.Message -match "password") {
            [ordered]@{ ok = $false; error = "password" } | ConvertTo-Json -Compress
            return
        }
        throw
    }
    # wdFormatXMLDocument (no macros) / wdFormatDocument97 / wdFormatRTF / wdFormatOpenDocumentText
    $fmt = @{ docx = 16; doc = 0; rtf = 6; odt = 23 }[$Format]
    if ($null -eq $fmt) { throw "Unknown format $Format" }
    # SaveAs2(FileName, FileFormat, LockComments, Password)
    if ($Password) { [void](Invoke-Com $d "SaveAs2" @($Out, $fmt, $false, $Password)) }
    else { [void](Invoke-Com $d "SaveAs2" @($Out, $fmt)) }
    [ordered]@{ ok = $true; out = $Out } | ConvertTo-Json -Compress
}
finally {
    if ($d) { [void](Invoke-Com $d "Close" @(0)) }   # wdDoNotSaveChanges
    $wd.DisplayAlerts = $alerts
    $wd.AutomationSecurity = $security
    if ($wd.Documents.Count -eq 0) { [void](Invoke-Com $wd "Quit" @(0)) }
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wd)
}
