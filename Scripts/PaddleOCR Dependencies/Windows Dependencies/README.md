# Windows Dependencies

Isolated Windows Python 3.11 virtual environment for running `Raw.py` (PP-OCR) and `Transaction.py` (PaddleOCR-VL-1.8) without system-wide package pollution.

## Host Hardware Tested

- OS: Windows (x64)
- CPU: Intel Core Ultra 5 125H (14 cores / 18 threads)
- RAM: 15.5 GB
- GPU: Intel Arc Integrated Graphics (no NVIDIA CUDA GPU — PaddlePaddle runs in CPU mode)
- Python: `3.11.9` (64-bit)

## Reproducible Setup

```powershell
cd "Scripts\PaddleOCR Dependencies\Windows Dependencies"
.\setup_windows.ps1 -PythonExe "<path-to-python311>\python.exe"
```

*(Also installs open-source **LibreOffice Calc** if desired for native `.xlsx` formula recalculation cross-checking, e.g., `winget install TheDocumentFoundation.LibreOffice`.)*

## Offline Reconstruction

Wheels cached in `.\wheels\` allow completely offline environment reconstruction:

```powershell
.\setup_windows.ps1 -Offline
```

## Shared Models

Pretrained weights in `..\Models\PP-OCR\` and `..\Models\PaddleOCR-VL\` are shared across Windows and CachyOS.
