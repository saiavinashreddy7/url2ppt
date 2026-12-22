# Reads the text in pictures with the OCR built into Windows 10/11 (Windows.Media.Ocr): nothing to install,
# nothing sent anywhere. Called by verify.py:
#   powershell -File ocr.ps1 -List pictures.json      (a JSON list of PNG/JPG paths)
# Prints one JSON line: {"lang": "en-US", "results": [{"path": ..., "lines": [...]}, ...]}
param([Parameter(Mandatory = $true)][string]$List)
$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics, ContentType = WindowsRuntime]
$asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq "AsTask" -and $_.GetParameters().Count -eq 1 -and
        $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
function Wait-Op($op, [Type]$type) {
    $task = $asTask.MakeGenericMethod($type).Invoke($null, @($op))
    $null = $task.Wait(-1)
    $task.Result
}
$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
if ($null -eq $engine) { throw "No OCR language is installed in Windows" }
$paths = Get-Content -Raw -Encoding UTF8 $List | ConvertFrom-Json
$out = @()
foreach ($p in $paths) {
    $lines = @()
    try {
        $file = Wait-Op ([Windows.Storage.StorageFile]::GetFileFromPathAsync($p)) ([Windows.Storage.StorageFile])
        $stream = Wait-Op ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
        $decoder = Wait-Op ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
        $bmp = Wait-Op ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
        $res = Wait-Op ($engine.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])
        foreach ($l in $res.Lines) { $lines += $l.Text }
        $stream.Dispose()
    }
    catch { $lines = @("__error__ " + $_.Exception.Message) }
    $out += [ordered]@{ path = $p; lines = $lines }
}
[ordered]@{ lang = $engine.RecognizerLanguage.LanguageTag; results = $out } | ConvertTo-Json -Compress -Depth 4
