# PaddleOCR Dependencies — Shared OCR Runtime & Model Hub

This directory hosts isolated, reproducible, OS-specific Python environments for **PP-OCR** (`PP-OCRv5_mobile`) and **PaddleOCR-VL** (`PaddleOCR-VL-1.8` + `PP-DocLayoutV4`), together with shared pretrained model weights usable across both **Windows** and **CachyOS (Linux)** and reusable by other Digital Brain projects.

## Directory Layout

```text
PaddleOCR Dependencies/
├── README.md
├── Windows Dependencies/
│   ├── README.md
│   ├── requirements-windows.txt
│   ├── requirements-windows.lock.txt   (111 exact pinned packages)
│   ├── wheels-windows.sha256           (114 SHA-256 verified Windows/pure wheels)
│   ├── setup_windows.ps1               (supports -Offline reconstruction)
│   ├── .venv/                          (local-only isolated Python 3.11.9 venv)
│   └── wheels/                         (local-only offline wheel cache)
├── CachyOS Dependencies/
│   ├── README.md
│   ├── requirements-cachyos.txt
│   ├── requirements-cachyos.lock.txt   (111 exact pinned Linux cp311 packages)
│   ├── wheels-cachyos.sha256           (114 SHA-256 verified Linux/pure wheels)
│   ├── cachyos-system-packages.txt     (223 Arch/CachyOS pacman packages & licenses)
│   ├── cachyos-system-packages.sha256  (official Arch core/extra SHA-256 manifest)
│   ├── setup_cachyos.sh                (supports OFFLINE_INSTALL=1 + PYTHON_STANDALONE_TAR)
│   └── wheels/                         (local-only offline Linux wheel cache)
└── Models/
    ├── PP-OCR/
    │   ├── README.md
    │   ├── manifest.json               (30 SHA-256 verified files)
    │   └── <model directories>         (local-only weights, shared across OSes)
    └── PaddleOCR-VL/
        ├── README.md
        ├── manifest.json               (56 SHA-256 verified files)
        └── <model directories>         (local-only weights, shared across OSes)
```

## External Offline Archive (`<offline-archive-root>`)

Large official installers, source tarballs, and Arch/CachyOS system packages can be preserved outside GitHub on external storage with SHA-256 manifests (`<offline-archive-root>/OFFLINE-ARCHIVE-MANIFEST.sha256`):

- `<offline-archive-root>/Python/3.11.9/`: `python-3.11.9-amd64.exe`, `Python-3.11.9.tar.xz` (+ `.asc`), and `cpython-3.11.9+20240814-x86_64-unknown-linux-gnu-install_only.tar.gz` (+ `.sha256`) for Arch/CachyOS.
- `<offline-archive-root>/PaddleOCR/PP-OCR/` and `<offline-archive-root>/PaddleOCR/PaddleOCR-VL/`: Official `PaddlePaddle/PaddleOCR` `v3.8.0` (`5cf92330404ea5860077b488557bdce2268e980e`).
- `<offline-archive-root>/PaddlePaddle/v3.4.0/Paddle-3.4.0.tar.gz` and `<offline-archive-root>/PaddleX/v3.8.0/PaddleX-3.8.0.tar.gz`.
- `<offline-archive-root>/LibreOffice/26.8.3.1/LibreOffice_26.8.3.1_Win_x86-64.msi` and `libreoffice-26.8.3.1.tar.xz` (+ `.asc`).
- `<offline-archive-root>/CachyOS-Packages/cachyos-pacman-closure.tar`: Complete 223-package Arch/CachyOS `x86_64` closure (`libreoffice-fresh 26.8.3-2`, Python toolchain, and OpenCV/PaddlePaddle shared system libraries, NTFS-safe POSIX tar).

## Upstream Sources & Licenses

| Component | Upstream URL | Version / Commit | License |
|---|---|---|---|
| Python (CPython) | `https://www.python.org/ftp/python/3.11.9/` | `3.11.9` | PSF-2.0 |
| python-build-standalone | `https://github.com/astral-sh/python-build-standalone` | `cpython-3.11.9+20240814` | PSF-2.0 / MPL-2.0 / MIT |
| PaddleOCR (PP-OCR + PaddleOCR-VL) | `https://github.com/PaddlePaddle/PaddleOCR` | `v3.8.0` (`5cf92330404ea5860077b488557bdce2268e980e`) | Apache-2.0 |
| PaddlePaddle (CPU Inference Framework) | `https://github.com/PaddlePaddle/Paddle` | `3.4.0` CPU | Apache-2.0 |
| PaddleX | `https://github.com/PaddlePaddle/PaddleX` | `3.8.0` | Apache-2.0 |
| LibreOffice | `https://downloadarchive.documentfoundation.org/libreoffice/old/26.8.3.1/` | `26.8.3.1` (Win) / `26.8.3-2` (Arch) | MPL-2.0 |
| OpenPyXL | `https://openpyxl.readthedocs.io/` | `3.1.5` | MIT |
| Pillow | `https://python-pillow.org/` | `13.0.0` | MIT-CMU |
| PyMuPDF (`fitz`) | `https://pymupdf.readthedocs.io/` | `2.2` | AGPL-3.0 (dual) |
| PyYAML | `https://pyyaml.org/` | `6.0.2` | MIT |
| pytest | `https://docs.pytest.org/` | `9.2.0` | MIT |
| psutil | `https://github.com/giampaolo/psutil` | `7.2.2` | BSD-3-Clause |
| tzdata | `https://github.com/python/tzdata` | `2026.6` | Apache-2.0 |

## Reusing This OCR Environment from Other Projects

Other local projects can invoke the isolated OS-appropriate interpreter directly without modifying system Python:

- **Windows**: `Scripts/PaddleOCR Dependencies/Windows Dependencies/.venv/Scripts/python.exe`
- **CachyOS / Linux**: `Scripts/PaddleOCR Dependencies/CachyOS Dependencies/.venv/bin/python`

Point `PADDLE_PDX_CACHE_HOME` or model directory parameters to `Scripts/PaddleOCR Dependencies/Models/` so pretrained weights are shared with zero duplication and 100% offline operation.
