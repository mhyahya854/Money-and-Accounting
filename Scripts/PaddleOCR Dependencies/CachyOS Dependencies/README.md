# CachyOS (Arch Linux x86_64) Dependencies

> **Platform Verification Status:** All Linux x86_64 CPython `3.11` wheels (114 files), lockfiles, SHA-256 manifests, portable Linux Python `3.11.9` runtime, CPython `3.11.9` source tarball, and the full 223-package Arch Linux `pacman` dependency closure (`libreoffice-fresh 26.8.3-2`, Python runtime/build toolchain, and OpenCV/PaddlePaddle shared system libraries) were downloaded, hash-verified, and dependency-graph-validated from Windows while native CachyOS was not booted. **Native execution and offline installation on a booted CachyOS machine remain to be verified once booted into CachyOS.**

## Why Python 3.11.9 Is Preserved Separately

Arch Linux / CachyOS `core` ships Python `3.14.10`, whereas `paddlepaddle==3.4.0` and `paddleocr==3.8.0` officially support Python `3.9–3.13`. Therefore, **two** offline Python `3.11.9` Linux options are preserved under `<offline-archive-root>/Python/3.11.9/`:

1. **Prebuilt standalone Linux x86_64 runtime** (fastest offline restore): `cpython-3.11.9+20240814-x86_64-unknown-linux-gnu-install_only.tar.gz` (SHA-256 verified against upstream `.sha256`).
2. **Official CPython source tarball** (compile-from-source fallback using the archived Arch build toolchain): `Python-3.11.9.tar.xz` (+ `.asc`).

## Preserved Offline Artifacts

- `requirements-cachyos.lock.txt`: 111 exact pinned Linux x86_64 (`cp311`) packages (`paddlepaddle==3.4.0`, `paddleocr==3.8.0`, `paddlex==3.8.0`, `openpyxl==3.1.5`, `pillow==13.0.0`, `pymupdf==2.2`, `PyYAML==6.0.2`, `tzdata==2026.6`, `pytest==9.2.0`, `psutil==7.2.2`, etc.).
- `wheels/`: 114 verified Linux `x86_64` / pure-Python `cp311` wheels (111 locked + `pip==26.3.1`, `setuptools==84.2.1`, `wheel==0.48.0`, zero Windows wheel contamination, 0 missing/mismatched `Requires-Dist` constraints verified for Linux `cp311`).
- `wheels-cachyos.sha256`: SHA-256 manifest for all 114 Linux wheels.
- `cachyos-system-packages.txt` and `cachyos-system-packages.sha256`: Full 223-package Arch/CachyOS `x86_64` offline dependency closure (`libreoffice-fresh 26.8.3-2`, `python`, `python-pip`, `python-virtualenv`, `libglvnd`, `libsm`, `libxext`, `libxrender`, `libxcrypt-compat`, `gcc`, `make`, `pkgconf`, `patch`, `binutils`, `zlib`, `openssl`, `libffi`, `sqlite`, `bzip2`, `xz`, `ncurses`, `readline`, `tk`, `gdbm` + all transitive dependencies). Actual `.pkg.tar.zst` archives (+ `.sig` signatures) are packed with exact POSIX filenames (preserving epoch `:` characters safely across NTFS external storage) inside `<offline-archive-root>/CachyOS-Packages/cachyos-pacman-closure.tar`.

## 100% Offline Reconstruction on CachyOS

1. **Install system packages (LibreOffice Calc + runtime/build libraries) offline:**
   Mount the external drive (e.g., `/mnt/ext/<offline-archive-root>`), extract the POSIX tar archive to a Linux filesystem, verify all 223 checksums, and install with `pacman -U`:
   ```bash
   mkdir -p /tmp/cachyos-pacman-offline
   tar -xf "<offline-archive-root>/CachyOS-Packages/cachyos-pacman-closure.tar" -C /tmp/cachyos-pacman-offline
   cd /tmp/cachyos-pacman-offline
   sha256sum -c "<offline-archive-root>/CachyOS-Packages/cachyos-system-packages.sha256"
   sudo pacman -U --needed *.pkg.tar.zst
   ```
   *(If online on CachyOS instead, run `sudo pacman -S --needed libreoffice-fresh libglvnd libsm libxext libxrender libxcrypt-compat base-devel`.)*

2. **Reconstruct the isolated Python 3.11.9 `.venv` completely offline:**
   ```bash
   cd "Scripts/PaddleOCR Dependencies/CachyOS Dependencies"
   chmod +x setup_cachyos.sh
   OFFLINE_INSTALL=1 \
     PYTHON_STANDALONE_TAR="<offline-archive-root>/Python/3.11.9/cpython-3.11.9+20240814-x86_64-unknown-linux-gnu-install_only.tar.gz" \
     ./setup_cachyos.sh
   ```

3. **Verify offline OCR & tests on native CachyOS:**
   ```bash
   ./.venv/bin/python -m pytest ../../Tests -v
   ```

## Shared Models

Pretrained model weights in `../Models/PP-OCR/` (30 files) and `../Models/PaddleOCR-VL/` (56 files) are OS-independent inference artifacts and are shared directly with Windows without duplication.
