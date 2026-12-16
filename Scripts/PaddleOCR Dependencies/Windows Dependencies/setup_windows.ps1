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
        & $VenvPy -m pip install --no-index --find-links "$subDrive\wheels" paddlepaddle==3.4.0
        & $VenvPy -m pip install --no-index --find-links "$subDrive\wheels" -r "$subDrive\requirements-windows.txt"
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
