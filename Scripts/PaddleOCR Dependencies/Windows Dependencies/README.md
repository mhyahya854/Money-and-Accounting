# Windows Dependencies

Isolated Windows x64 (`win_amd64`, CPython `3.11.9`) virtual environment for running `Raw.py` (PP-OCR) and `Transaction.py` (PaddleOCR-VL-1.8) and all financial intelligence engines without system-wide package pollution or internet access.

## Host Hardware & Software Verified

- OS: Windows x64
- CPU: Intel Core Ultra 5 125H (14 cores / 18 threads)
- RAM: 15.5 GB
- GPU: Intel Arc Integrated Graphics (CPU inference mode)
- Python: `3.11.9` (64-bit) — offline installer & source archived under `<offline-archive-root>\Python\3.11.9\`
- LibreOffice Calc: `26.8.3.1` (64-bit) — offline MSI & source archived under `<offline-archive-root>\LibreOffice\26.8.3.1\`

## Preserved Offline Artifacts

- `requirements-windows.lock.txt`: 111 exact pinned packages (`paddlepaddle==3.4.0`, `paddleocr==3.8.0`, `paddlex==3.8.0`, `openpyxl==3.1.5`, `pillow==13.0.0`, `pymupdf==2.2`, `PyYAML==6.0.2`, `tzdata==2026.6`, `pytest==9.2.0`, `psutil==7.2.2`, etc.).
- `wheels/`: 114 verified Windows x64 / pure-Python wheels (111 locked packages + `pip==26.3.1`, `setuptools==84.2.1`, `wheel==0.48.0`, zero unused duplicates).
- `wheels-windows.sha256`: SHA-256 checksum manifest for all 114 wheels.
- External source & installer archive (`<offline-archive-root>\`):
  - `Python\3.11.9\python-3.11.9-amd64.exe` + `Python-3.11.9.tar.xz` (+ GPG `.asc` signatures)
  - `LibreOffice\26.8.3.1\LibreOffice_26.8.3.1_Win_x86-64.msi` + `libreoffice-26.8.3.1.tar.xz` (+ `.asc`)
  - `PaddleOCR\PP-OCR\` and `PaddleOCR\PaddleOCR-VL\` (official `v3.8.0`, commit `5cf92330404ea5860077b488557bdce2268e980e`)
  - `PaddlePaddle\v3.4.0\Paddle-3.4.0.tar.gz`
  - `PaddleX\v3.8.0\PaddleX-3.8.0.tar.gz`

## 100% Offline Reconstruction (Fresh Windows Machine)

1. Install Python `3.11.9` offline from `<offline-archive-root>\Python\3.11.9\python-3.11.9-amd64.exe` (enable PATH / pip).
2. Install LibreOffice `26.8.3.1` offline from `<offline-archive-root>\LibreOffice\26.8.3.1\LibreOffice_26.8.3.1_Win_x86-64.msi`.
3. Reconstruct the isolated Python `.venv` completely offline (verifies all 114 SHA-256 wheel checksums, resolves all dependencies with `--no-index`, and runs `pip check`):

```powershell
cd "Scripts\PaddleOCR Dependencies\Windows Dependencies"
.\setup_windows.ps1 -PythonExe "<path-to-python311>\python.exe" -Offline
```

## Shared Models

Pretrained weights in `..\Models\PP-OCR\` (30 files) and `..\Models\PaddleOCR-VL\` (56 files) are verified by `manifest.json` SHA-256 manifests and shared across Windows and CachyOS.

## Windows System Prerequisites Note

On a clean Windows installation, CPython 3.11 and native C++ wheels (`paddlepaddle`, `opencv-contrib-python`, `onnxruntime`) depend on the standard Windows Universal CRT / Microsoft Visual C++ 2015–2022 x64 runtime DLLs (`vcruntime140.dll`, `msvcp140.dll`), which are bundled with Python 3.11 / Windows Update or Microsoft's redistributable. No proprietary Python libraries or cloud services are required.
