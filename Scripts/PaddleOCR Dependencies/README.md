# PaddleOCR Dependencies — Shared OCR Runtime & Model Hub

This directory hosts isolated, reproducible, OS-specific Python environments for **PP-OCR** (`PP-OCRv5_mobile`) and **PaddleOCR-VL** (`PaddleOCR-VL-1.8` + `PP-DocLayoutV4`), together with shared pretrained model weights usable across both **Windows** and **CachyOS (Linux)** and reusable by other Digital Brain projects.

## Directory Layout

```text
PaddleOCR Dependencies/
├── README.md
├── Windows Dependencies/
│   ├── README.md
│   ├── requirements-windows.txt
│   ├── requirements-windows.lock.txt   (generated after verified install)
│   ├── setup_windows.ps1
│   ├── .venv/                          (local-only isolated Python 3.11 venv)
│   └── wheels/                         (local-only offline wheel cache)
├── CachyOS Dependencies/
│   ├── README.md
│   ├── requirements-cachyos.txt
│   └── setup_cachyos.sh
└── Models/
    ├── PP-OCR/
    │   ├── README.md
    │   ├── manifest.json
    │   └── <model directories>         (local-only weights, shared across OSes)
    └── PaddleOCR-VL/
        ├── README.md
        ├── manifest.json
        └── <model directories>         (local-only weights, shared across OSes)
```

## Upstream Sources & Licenses

| Component | Upstream URL | Version / Commit | License |
|---|---|---|---|
| PaddleOCR (PP-OCR + PaddleOCR-VL) | `https://github.com/PaddlePaddle/PaddleOCR` | `v3.8.0` (`5cf92330404ea5860077b488557bdce2268e980e`) | Apache-2.0 |
| PaddlePaddle (CPU Inference Framework) | `https://github.com/PaddlePaddle/Paddle` | `3.x` CPU stable | Apache-2.0 |
| PaddleX | `https://github.com/PaddlePaddle/PaddleX` | `3.8.x` | Apache-2.0 |
| OpenPyXL | `https://openpyxl.readthedocs.io/` | `>=3.1.0` | MIT |
| Pillow | `https://python-pillow.org/` | `>=10.0.0` | MIT-CMU |
| PyMuPDF (`fitz`) | `https://pymupdf.readthedocs.io/` | `>=1.24.0` | AGPL-3.0 |
| PyYAML | `https://pyyaml.org/` | `>=6.0` | MIT |

## Reusing This OCR Environment from Other Projects

Other local projects can invoke the isolated OS-appropriate interpreter directly without modifying system Python:

- **Windows**: `Scripts/PaddleOCR Dependencies/Windows Dependencies/.venv/Scripts/python.exe`
- **CachyOS / Linux**: `Scripts/PaddleOCR Dependencies/CachyOS Dependencies/.venv/bin/python`

Point `PADDLE_PDX_CACHE_HOME` or model directory parameters to `Scripts/PaddleOCR Dependencies/Models/` so pretrained weights are shared with zero duplication and 100% offline operation.
