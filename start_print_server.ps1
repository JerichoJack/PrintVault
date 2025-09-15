# start_print_server.ps1
# Cleaned-up PowerShell starter for print server + Updog

# --- Load config.env ---
$configFile = Join-Path $PSScriptRoot "config.env"
if (-not (Test-Path $configFile)) {
    Write-Error "ERROR: config.env not found at $configFile"
    exit 1
}

# --- Function to parse config.env ---
function Get-Config {
    param($path)
    $config = @{}
    Get-Content $path | ForEach-Object {
        $line = $_.Trim()
        if ($line -and -not $line.StartsWith("#")) {
            $split = $line -split "=", 2
            if ($split.Count -eq 2) {
                $name = $split[0].Trim()
                $value = $split[1].Trim()
                $config[$name] = $value
            }
        }
    }

    # Expand %PROJECT_DIR% references safely
    $keys = $config.Keys | ForEach-Object { $_ }
    foreach ($key in $keys) {
        if ($config[$key] -match '%PROJECT_DIR%') {
            $config[$key] = $config[$key] -replace '%PROJECT_DIR%', $config['PROJECT_DIR']
        }
    }

    return $config
}

$config = Get-Config $configFile

# --- Debug: show key values ---
Write-Host "PROJECT_DIR=$($config.PROJECT_DIR)"
Write-Host "VENV_DIR=$($config.VENV_DIR)"
Write-Host "SHARE_FOLDER=$($config.SHARE_FOLDER)"
Write-Host "LOGS_DIR=$($config.LOGS_DIR)"
Write-Host "UPDOG_PORT=$($config.UPDOG_PORT)"
Write-Host "UPDOG_USERNAME=$($config.UPDOG_USERNAME)"
Write-Host "UPDOG_PASSWORD=$($config.UPDOG_PASSWORD)"
Write-Host ""

# --- Set virtual environment Python path ---
$venvPython = Join-Path $config.VENV_DIR "Scripts\python.exe"
if (-not (Test-Path $venvPython)) {
    Write-Error "ERROR: Virtual environment not found at $venvPython. Please run install_print_server.ps1 first."
    exit 1
}

# --- Start folder print monitor ---
Write-Host "Starting folder print monitor..."
$monitorScript = $config.WATCH_MONITOR_SCRIPT
$shareFolder   = $config.SHARE_FOLDER
$env:SHARE_FOLDER = $shareFolder  # ensure monitor sees expanded path

$monitorCmd = @"
cd '$($config.PROJECT_DIR)'
[console]::Title = 'Folder Print Monitor'
& '$venvPython' '$monitorScript'
"@

Start-Process powershell -ArgumentList "-NoExit", "-Command", $monitorCmd -WindowStyle Normal -WorkingDirectory $config.PROJECT_DIR

Start-Sleep -Seconds 2

# --- Start Updog server (live + log handled by Python) ---
Write-Host "Starting Updog server on ${LOCAL_IP}:$($config.UPDOG_PORT)..."
$logPath = Join-Path $config.LOGS_DIR "updog_server.log"

# --- Build standard Updog arguments ---
$cliArgs = @(
    "-d `"$shareFolder`"",
    "-p $($config.UPDOG_PORT)",
    "--username `"$($config.UPDOG_USERNAME)`"",
    "--password `"$($config.UPDOG_PASSWORD)`"",
    "--logfile `"$logPath`""
)

# --- Add extra UPDOG_* options (with --updog- prefix) ---
$config.Keys | Where-Object { $_ -like "UPDOG_*" } | ForEach-Object {
    $key = $_
    # Skip standard args already passed
    if ($key -notin "UPDOG_USERNAME","UPDOG_PASSWORD","UPDOG_PORT","UPDOG_FOLDER") {
        $value = $config[$key] -split "#" | Select-Object -First 1
        $value = $value.Trim()
        if ($value -ne "") {
            $argName = "--" + ($key.ToLower() -replace "_","-")
            $cliArgs += "$argName `"$value`""
        }
    }
}

# --- Build CMD command ---
$updogCmd = "title Updog Server & cd /d `"$($config.PROJECT_DIR)`" & `"$venvPython`" -u -m updog $($cliArgs -join ' ')"

# --- Launch Updog in a new CMD window ---
Start-Process -FilePath "cmd.exe" -ArgumentList "/k", $updogCmd -WorkingDirectory $config.PROJECT_DIR -WindowStyle Normal
