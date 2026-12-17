# Reproducible isolated Windows environment setup for Money and Accounting
# Keeps all Python packages inside Windows Dependencies\.venv and shares pretrained models
# from ..\Models\PP-OCR and ..\Models\PaddleOCR-VL.
#
# Automatically maps a temporary `subst` drive during pip installation so packages with deep
# internal paths (e.g., paddlepaddle C++ headers and modelscope) install cleanly even when
# Windows LongPathsEnabled is 0 (260-character MAX_PATH limit).

param(
    [string]$PythonExe = "python",
    [switch]$Offline
)

$ErrorActionPreference = "Stop"
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$VenvDir = Join-Path $ScriptDir ".venv"
$WheelsDir = Join-Path $ScriptDir "wheels"
$ReqFile = Join-Path $ScriptDir "requirements-windows.txt"
$LockFile = Join-Path $ScriptDir "requirements-windows.lock.txt"

Write-Output "=== Money and Accounting — Windows Dependency Setup ==="
Write-Output "Target venv: $VenvDir"

New-Item -ItemType Directory -Force -Path $WheelsDir | Out-Null

if (-not (Test-Path (Join-Path $VenvDir "Scripts\python.exe"))) {
    & $PythonExe -m venv $VenvDir
}

$usedLetters = (Get-PSDrive -PSProvider FileSystem).Name
$driveLetter = @('Z','Y','X','W','V','U','T','S','R','Q','P') | Where-Object { $usedLetters -notcontains $_ } | Select-Object -First 1
if (-not $driveLetter) { throw "No free drive letter available for temporary subst during pip install." }
$subDrive = "${driveLetter}:"

subst $subDrive $ScriptDir
try {
    $VenvPy = "$subDrive\.venv\Scripts\python.exe"

    if ($Offline) {
        Write-Output "Running 100% offline installation from $subDrive\wheels ..."
        $WheelManifest = Join-Path $ScriptDir "wheels-windows.sha256"
        if (Test-Path $WheelManifest) {
            Write-Output "Verifying wheel SHA-256 checksums against wheels-windows.sha256..."
            foreach ($line in Get-Content $WheelManifest) {
                $trimmed = $line.Trim()
                if (-not $trimmed -or $trimmed.StartsWith("#")) { continue }
                $parts = $trimmed -split "\s+", 2
                if ($parts.Count -ne 2) { throw "Malformed line in wheels-windows.sha256: $line" }
                $expectedHash = $parts[0].ToLowerInvariant()
                $wheelName = $parts[1].Trim()
                $wheelPath = Join-Path $WheelsDir $wheelName
                if (-not (Test-Path $wheelPath)) { throw "Missing offline wheel: $wheelName" }
                $actualHash = (Get-FileHash -Path $wheelPath -Algorithm SHA256).Hash.ToLowerInvariant()
                if ($actualHash -ne $expectedHash) {
                    throw "Wheel SHA-256 mismatch for ${wheelName}: expected $expectedHash, got $actualHash"
                }
            }
            Write-Output "All wheel SHA-256 checksums verified."
        }
        if (Test-Path $LockFile) {
            & $VenvPy -m pip install --no-index --find-links "$subDrive\wheels" pip==26.3.1 setuptools==84.2.1 wheel==0.48.0
            if ($LASTEXITCODE -ne 0) { throw "Offline bootstrap pip/setuptools/wheel install failed with exit code $LASTEXITCODE." }
            & $VenvPy -m pip install --no-index --find-links "$subDrive\wheels" -r "$subDrive\requirements-windows.lock.txt"
        } else {
            & $VenvPy -m pip install --no-index --find-links "$subDrive\wheels" paddlepaddle==3.4.0
            & $VenvPy -m pip install --no-index --find-links "$subDrive\wheels" -r "$subDrive\requirements-windows.txt"
        }
        if ($LASTEXITCODE -ne 0) { throw "Offline pip install failed with exit code $LASTEXITCODE." }
        & $VenvPy -m pip check
        if ($LASTEXITCODE -ne 0) { throw "pip check detected broken dependencies (exit code $LASTEXITCODE)." }
    } else {
        & $VenvPy -m pip install --upgrade pip wheel setuptools
        Write-Output "Installing PaddlePaddle CPU..."
        & $VenvPy -m pip install paddlepaddle==3.4.0 -i https://www.paddlepaddle.org.cn/packages/stable/cpu/
        Write-Output "Installing PaddleOCR 3.8.0 [doc-parser] and accounting libraries..."
        & $VenvPy -m pip install -r "$subDrive\requirements-windows.txt"
        Write-Output "Writing frozen lockfile..."
        & $VenvPy -m pip freeze | Out-File -FilePath $LockFile -Encoding utf8
    }
} finally {
    subst $subDrive /d
}

$RealPy = Join-Path $VenvDir "Scripts\python.exe"
Write-Output "Verifying imports from real path..."
& $RealPy -c "import paddle, paddleocr, paddlex, openpyxl, pymupdf; print('paddle:', paddle.__version__, 'paddleocr:', paddleocr.__version__, 'paddlex:', paddlex.__version__)"
Write-Output "Windows setup complete."
