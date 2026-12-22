# Starts the converter API at http://127.0.0.1:8503 (docs: http://127.0.0.1:8503/docs)
Set-Location $PSScriptRoot
# Optional: put the app's temp folders somewhere other than the system temp (TEMP_DIR in .env).
if (Test-Path .env) {
    $t = Select-String -Path .env -Pattern '^\s*TEMP_DIR\s*=\s*(.+)$' | Select-Object -First 1
    if ($t) {
        $dir = $t.Matches[0].Groups[1].Value.Trim().Trim('"')
        if ($dir) {
            New-Item -ItemType Directory -Force -Path $dir | Out-Null
            $env:TEMP = $dir
            $env:TMP = $dir
        }
    }
}
$port = $env:API_PORT
if (-not $port -and (Test-Path .env)) {   # only the API_PORT line of .env is read here
    $line = Select-String -Path .env -Pattern '^\s*API_PORT\s*=\s*(\d+)' | Select-Object -First 1
    if ($line) { $port = $line.Matches[0].Groups[1].Value }
}
if (-not $port) { $port = "8503" }
.\.venv\Scripts\python -m uvicorn api:app --host 127.0.0.1 --port $port
