# CachyOS (Arch Linux) Dependencies

> **Verification Notice:** This directory was prepared from Windows while CachyOS was not booted. Native CachyOS installation and runtime execution have **not** yet been verified on live CachyOS hardware and must be run once booted into CachyOS.

## Prerequisites on CachyOS

Install minimal system packages via `pacman`:

```bash
sudo pacman -S --needed python python-pip python-virtualenv libreoffice-fresh
```

*(Note: PaddleOCR 3.8.0 / PaddlePaddle 3.x officially supports Python 3.9–3.13. If CachyOS ships Python 3.14+, install Python 3.11 or 3.12 via `pyenv`, `uv`, or AUR and run `PYTHON_BIN=python3.11 ./setup_cachyos.sh`.)*

## Installation

```bash
cd "Scripts/PaddleOCR Dependencies/CachyOS Dependencies"
chmod +x setup_cachyos.sh
./setup_cachyos.sh
```

## Shared Models

Pretrained model weights in `../Models/PP-OCR/` and `../Models/PaddleOCR-VL/` are OS-independent inference artifacts and are automatically shared between Windows and CachyOS without re-downloading.

## Offline Wheel Archiving (Optional on CachyOS)

To cache Linux wheels locally for full offline reconstruction on CachyOS:

```bash
./.venv/bin/python -m pip download -d ./wheels paddlepaddle -i https://www.paddlepaddle.org.cn/packages/stable/cpu/
./.venv/bin/python -m pip download -d ./wheels -r ./requirements-cachyos.txt
```

Then reinstall offline anytime with:

```bash
OFFLINE_INSTALL=1 ./setup_cachyos.sh
```
