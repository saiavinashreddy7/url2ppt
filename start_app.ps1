# Starts the Streamlit UI at http://localhost:8502
Set-Location $PSScriptRoot
# Optional: put the app's temp folders somewhere other than the system temp (TEMP_DIR in .env).
# Leave it unset to use the system temp -- then the app, the API and the tests all sweep the same place.
# If you do set it, add the same path to CLEANUP_DIRS so a differently started process still sweeps it.
if (Test-Path .env) {
    $line = Select-String -Path .env -Pattern '^\s*TEMP_DIR\s*=\s*(.+)$' | Select-Object -First 1
    if ($line) {
        $dir = $line.Matches[0].Groups[1].Value.Trim().Trim('"')
        if ($dir) {
            New-Item -ItemType Directory -Force -Path $dir | Out-Null
            $env:TEMP = $dir
            $env:TMP = $dir
        }
    }
}
.\.venv\Scripts\python -m streamlit run app.py --server.port 8502 --server.address 127.0.0.1 --server.headless true --browser.gatherUsageStats false
