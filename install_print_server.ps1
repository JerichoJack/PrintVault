# install_print_server.ps1
# Windows Print Server Setup Script in PowerShell
# Uses config.env for all variables and saves timestamped log

# --- Load config.env with proper variable expansion ---
$configPath = Join-Path $PSScriptRoot "config.env"
if (-not (Test-Path $configPath)) {
    Write-Host "ERROR: config.env not found in $PSScriptRoot"
    exit 1
}

# Load and expand variables from config.env
Get-Content $configPath | ForEach-Object {
    if ($_ -match "^\s*([^#=]+)=(.+)$") {
        $key = $matches[1].Trim()
        $val = $matches[2].Trim()
        # Expand environment variables in value
        $expandedVal = [Environment]::ExpandEnvironmentVariables($val)
        Set-Item -Path "Env:$key" -Value $expandedVal
    }
}

# --- Expand variables we need ---
$PROJECT_DIR    = [Environment]::ExpandEnvironmentVariables($env:PROJECT_DIR)
$VENV_DIR       = [Environment]::ExpandEnvironmentVariables($env:VENV_DIR)
$INSTALLERS_DIR = [Environment]::ExpandEnvironmentVariables($env:INSTALLERS_DIR)
$LOGS_DIR       = [Environment]::ExpandEnvironmentVariables($env:LOGS_DIR)

$UPDOG_FOLDER     = [Environment]::ExpandEnvironmentVariables($env:UPDOG_FOLDER)
$PYTHON_INSTALLER = [Environment]::ExpandEnvironmentVariables($env:PYTHON_INSTALLER)
$PYTHON_URL       = [Environment]::ExpandEnvironmentVariables($env:PYTHON_URL)
$PYTHON_VERSION   = [Environment]::ExpandEnvironmentVariables($env:PYTHON_VERSION)

$REQUIREMENTS_IN  = [Environment]::ExpandEnvironmentVariables($env:REQUIREMENTS_IN)
$REQUIREMENTS     = [Environment]::ExpandEnvironmentVariables($env:REQUIREMENTS_TXT)
$VERIFY_PACKAGES_SCRIPT = [Environment]::ExpandEnvironmentVariables($env:VERIFY_PACKAGES_SCRIPT)

$GPG_INSTALLER = [Environment]::ExpandEnvironmentVariables($env:GPG_INSTALLER)
$GPG_PATH_X86  = [Environment]::ExpandEnvironmentVariables($env:GPG_PATH_X86)
$GPG_PATH_X64  = [Environment]::ExpandEnvironmentVariables($env:GPG_PATH_X64)

$QPDF_ZIP      = [Environment]::ExpandEnvironmentVariables($env:QPDF_ZIP)
$QPDF_SHA_FILE = [Environment]::ExpandEnvironmentVariables($env:QPDF_SHA_FILE)
$QPDF_URL      = [Environment]::ExpandEnvironmentVariables($env:QPDF_URL)
$QPDF_SHA_URL  = [Environment]::ExpandEnvironmentVariables($env:QPDF_SHA_URL)
$qpdfDest      = Join-Path $VENV_DIR "Scripts\qpdf.exe"

# Python helpers
$venvPython   = Join-Path $VENV_DIR "Scripts\python.exe"
$venvPip      = Join-Path $VENV_DIR "Scripts\pip.exe"

# --- Logging setup ---
$timestamp = Get-Date -Format "yyyy-MM-dd_HH-mm-ss"
if (-not (Test-Path $LOGS_DIR)) { New-Item -ItemType Directory -Path $LOGS_DIR | Out-Null }
$logFile = Join-Path $LOGS_DIR "install_print_server_$timestamp.log"
function Log { param($msg) Write-Host $msg; $msg | Out-File -FilePath $logFile -Append }

Log "=== Windows Print Server Setup Script ==="

# --- Step 1: Download Python ---
Log "=== Step 1: Checking Python installer ==="
if (-not (Test-Path $PYTHON_INSTALLER)) {
    Log "Downloading Python $PYTHON_VERSION installer..."
    Invoke-WebRequest -Uri $PYTHON_URL -OutFile $PYTHON_INSTALLER
} else {
    Log "Python installer already exists, skipping."
}

# --- Step 2: Install Python if missing ---
Log "=== Step 2: Checking Python installation ==="
$pythonInstalled = $false
try {
    $ver = & python --version
    if ($ver -match $PYTHON_VERSION) { $pythonInstalled = $true }
} catch {}

if ($pythonInstalled) {
    Log "Python $PYTHON_VERSION already installed."
} else {
    Log "Installing Python $PYTHON_VERSION silently..."
    Start-Process -FilePath $PYTHON_INSTALLER -ArgumentList "/quiet InstallAllUsers=1 PrependPath=1 Include_test=0" -Wait
    Start-Sleep -Seconds 5
}

# --- Step 3: Verify Python ---
Log "=== Step 3: Verifying Python ==="
try {
    $ver = & python --version
    Log "Python version: $ver"
} catch {
    Log "ERROR: Python installation failed. Exiting."
    pause
    exit 1
}

# --- Step 4: Create virtual environment ---
Log "=== Step 4: Creating venv ==="
if (-not (Test-Path $VENV_DIR)) {
    & python -m venv $VENV_DIR
    Log "Virtual environment created at $VENV_DIR"
} else {
    Log "Virtual environment already exists at $VENV_DIR"
}

# --- Step 5: Upgrade pip, setuptools, wheel ---
Log "=== Step 5: Upgrading pip, setuptools, wheel ==="
try {
    $upgradeOutput = & $venvPython -m pip install --upgrade --no-cache-dir pip==25.2 setuptools==80.9.0 wheel==0.45.1 2>&1
    Log $upgradeOutput
    if ($LASTEXITCODE -ne 0) {
        Log "ERROR: Failed to upgrade pip/setuptools/wheel."
        pause
        exit 1
    }
} catch {
    Log "ERROR: Exception while upgrading pip/setuptools/wheel: $_"
    pause
    exit 1
}

# --- Step 6: Ensure pip-tools, pip-audit, and python-dotenv are installed ---
Log "=== Step 6: Installing pip-tools, pip-audit, python-dotenv ==="
$packagesToCheck = @{
    "pip-tools" = "7.5.0"
    "pip-audit" = "2.9.0"
    "python-dotenv" = "1.1.1"
}

foreach ($pkg in $packagesToCheck.Keys) {
    try {
        & $venvPip show $pkg > $null 2>&1
        if ($LASTEXITCODE -ne 0) {
            Log "Installing $pkg==$($packagesToCheck[$pkg])..."
            $installOutput = & $venvPip install --no-cache-dir "$pkg==$($packagesToCheck[$pkg])" 2>&1
            Log $installOutput
            if ($LASTEXITCODE -ne 0) {
                Log "ERROR: Failed to install $pkg."
                pause
                exit 1
            }
        } else {
            Log "$pkg already installed."
        }
    } catch {
        Log "ERROR: Exception while checking/installing ${pkg}: ${_}"
        pause
        exit 1
    }
}

# --- Step 7: Generate requirements.txt with hashes ---
Log "=== Step 7: Generating requirements.txt ==="
if (-not (Test-Path $REQUIREMENTS_IN)) {
    Log "ERROR: $REQUIREMENTS_IN not found!"
    pause
    exit 1
}
try {
    & $venvPython -m piptools compile --generate-hashes --allow-unsafe --strip-extras $REQUIREMENTS_IN -o $REQUIREMENTS
    if ($LASTEXITCODE -ne 0) {
        Log "ERROR: piptools failed to generate requirements.txt"
        pause
        exit 1
    }
    Log "requirements.txt generated successfully."
} catch {
    Log "ERROR: Exception while generating requirements.txt: $_"
    pause
    exit 1
}

# --- Step 8: Run pip-audit ---
Log "=== Step 8: Running pip-audit ==="
try {
    # Run pip-audit with JSON output
    $auditJson = & $venvPython -m pip_audit -r $REQUIREMENTS -f json 2>&1

    if ($LASTEXITCODE -ne 0) {
        Log "=== Vulnerability Report (pip-audit) ==="
        try {
            $auditData = $auditJson | ConvertFrom-Json
            foreach ($pkg in $auditData) {
                $name = $pkg.name
                $version = $pkg.version
                foreach ($vuln in $pkg.vulns) {
                    $id = $vuln.id
                    $fixVersions = ($vuln.fix_versions -join ", ")
                    if (-not $fixVersions) { $fixVersions = "No fix available" }
                    Log ("Package: {0} {1}`n   Vulnerability: {2}`n   Fix Versions: {3}" -f $name, $version, $id, $fixVersions)
                }
            }
        } catch {
            # Fall back to raw output if JSON parsing fails
            Log "Failed to parse JSON report, raw output:"
            Log $auditJson
        }

        Log "ERROR: Vulnerable packages detected. Aborting installation."
        pause
        exit 1
    } else {
        Log "pip-audit completed successfully. No known vulnerabilities found."
    }
} catch {
    Log "ERROR: Exception while running pip-audit: $_"
    pause
    exit 1
}

# --- Step 9: Install packages from requirements.txt ---
Log "=== Step 9: Installing packages from requirements.txt ==="
try {
    $installOutput = & $venvPip install --no-cache-dir --require-hashes -r $REQUIREMENTS 2>&1
    Log $installOutput
    if ($LASTEXITCODE -ne 0) {
        Log "ERROR: Failed to install packages from $REQUIREMENTS"
        pause
        exit 1
    }
} catch {
    Log "ERROR: Exception while installing packages: $_"
    pause
    exit 1
}

# --- Step 10: Verify installed packages ---
Log "=== Step 10: Verifying installed packages ==="
try {
    & $venvPython $VERIFY_PACKAGES_SCRIPT
    Log "verify_packages.py exit code: $LASTEXITCODE"
    if ($LASTEXITCODE -ne 0) {
        Log "ERROR: Package verification failed."
        pause
        exit 1
    } else {
        Log "Package verification passed."
    }
} catch {
    Log "ERROR: Failed to run ${VERIFY_PACKAGES_SCRIPT}: ${_}"
    pause
    exit 1
}

# --- Step 11: Ensure gpg.exe exists ---
Log "=== Step 11: Checking GPG ==="
$gpgExe = ""
if ($GPG_PATH_X86 -and (Test-Path $GPG_PATH_X86)) {
    $gpgExe = $GPG_PATH_X86
} elseif ($GPG_PATH_X64 -and (Test-Path $GPG_PATH_X64)) {
    $gpgExe = $GPG_PATH_X64
}

if (-not $gpgExe) {
    if ($GPG_INSTALLER -and (Test-Path $GPG_INSTALLER)) {
        Log "Launching Gpg4win installer..."
        Log "IMPORTANT: On the 'Choose Components' page, ensure ONLY 'GnuPG' is checked. UNcheck all other options."
        try {
            Start-Process -FilePath $GPG_INSTALLER -Wait -PassThru | ForEach-Object { Log $_.ToString() }
        } catch {
            Log "ERROR: Failed to launch Gpg4win installer: $_"
            pause
            exit 1
        }

        if ($GPG_PATH_X86 -and (Test-Path $GPG_PATH_X86)) { $gpgExe = $GPG_PATH_X86 }
        elseif ($GPG_PATH_X64 -and (Test-Path $GPG_PATH_X64)) { $gpgExe = $GPG_PATH_X64 }
    } else {
        Log "ERROR: gpg4win installer not found at $GPG_INSTALLER. Cannot install gpg.exe."
        pause
        exit 1
    }
}

if ($gpgExe) {
    Log "Found gpg.exe at $gpgExe"
} else {
    Log "ERROR: gpg.exe not found after installation."
    pause
    exit 1
}

# --- Step 12: Download and verify qpdf ---
Log "=== Step 12: Downloading qpdf ==="
if (-not (Test-Path $qpdfDest)) {
    try {
        Invoke-WebRequest -Uri $QPDF_URL -OutFile $QPDF_ZIP -UseBasicParsing
        Invoke-WebRequest -Uri $QPDF_SHA_URL -OutFile $QPDF_SHA_FILE -UseBasicParsing
    } catch {
        Log "ERROR: Failed to download qpdf files: $_"
        pause
        exit 1
    }

    Log "Verifying SHA256 checksum..."
    try {
        $localHash = (Get-FileHash $QPDF_ZIP -Algorithm SHA256).Hash
        $shaContent = Get-Content $QPDF_SHA_FILE
        $qpdfFileName = [System.IO.Path]::GetFileName($QPDF_ZIP)
        $line = $shaContent | Where-Object { $_ -match "$qpdfFileName" -and $_ -notmatch '^-'}
        if (-not $line) {
            Log "ERROR: Could not find SHA256 hash for $QPDF_ZIP in $QPDF_SHA_FILE"
            pause
            exit 1
        }
        $remoteHash = ($line -split '\s+')[0].Trim()
        if ($localHash -ne $remoteHash) {
            Log "ERROR: qpdf checksum verification failed!"
            pause
            exit 1
        } else {
            Log "qpdf checksum verified successfully."
        }
    } catch {
        Log "ERROR: SHA256 verification failed: $_"
        pause
        exit 1
    }

    Log "Extracting qpdf.exe..."
    try {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        [System.IO.Compression.ZipFile]::ExtractToDirectory($QPDF_ZIP, "qpdf_temp")
        $qpdfExePath = Get-ChildItem -Path "qpdf_temp" -Filter "qpdf.exe" -Recurse | Select-Object -First 1
        if ($qpdfExePath) {
            Copy-Item $qpdfExePath.FullName $qpdfDest -Force
            Log "qpdf.exe copied to $qpdfDest"
        } else {
            Log "ERROR: qpdf.exe not found in extracted files!"
            pause
            exit 1
        }
    } catch {
        Log "ERROR: Failed to extract qpdf.exe: $_"
        pause
        exit 1
    }

    Remove-Item -Recurse -Force "qpdf_temp"
    Remove-Item $QPDF_ZIP, $QPDF_SHA_FILE
} else {
    Log "qpdf.exe already exists, skipping download."
}

# --- Step 13: Copy the 'updog' folder ---
Log "=== Step 13: Copying 'updog' folder ==="
$sourceFolder = Join-Path $PROJECT_DIR "updog"
$destinationFolder = Join-Path $VENV_DIR "Lib\site-packages\updog"

try {
    if (-not (Test-Path $sourceFolder)) {
        Log "ERROR: Source 'updog' folder '$sourceFolder' does not exist."
        exit 1
    }

    Copy-Item -Path $sourceFolder -Destination $destinationFolder -Recurse -Force
    Log "Successfully copied 'updog' folder to '$destinationFolder'."
} catch {
    Log "ERROR: Failed to copy 'updog' folder: $_"
    pause
    exit 1
}

Log "=== Setup Complete! ==="
pause
