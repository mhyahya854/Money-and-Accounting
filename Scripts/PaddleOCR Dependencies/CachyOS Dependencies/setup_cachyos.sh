#!/usr/bin/env bash
set -euo pipefail

# Reproducible isolated CachyOS (Arch Linux) environment setup for Money and Accounting
# Keeps all Python packages inside CachyOS Dependencies/.venv and shares pretrained models
# from ../Models/PP-OCR and ../Models/PaddleOCR-VL.

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
VENV_DIR="${SCRIPT_DIR}/.venv"
WHEELS_DIR="${SCRIPT_DIR}/wheels"
PYTHON_BIN="${PYTHON_BIN:-python3}"

echo "=== Money and Accounting — CachyOS Dependency Setup ==="
echo "Target venv: ${VENV_DIR}"

if ! command -v "${PYTHON_BIN}" >/dev/null 2>&1; then
    echo "ERROR: ${PYTHON_BIN} not found. Install Python 3.11/3.12 via pacman (e.g., sudo pacman -S python python-virtualenv)." >&2
    exit 1
fi

PY_VER="$("${PYTHON_BIN}" -c 'import sys; print(f"{sys.version_info.major}.{sys.version_info.minor}")')"
echo "Detected Python ${PY_VER}"
case "${PY_VER}" in
    3.9|3.10|3.11|3.12|3.13) ;;
    *)
        echo "WARNING: PaddlePaddle/PaddleOCR 3.8.0 officially supports Python 3.9–3.13 (detected ${PY_VER})." >&2
        echo "Tip: Set PYTHON_BIN=python3.11 if Arch/CachyOS default python is newer." >&2
        ;;
esac

mkdir -p "${WHEELS_DIR}"

if [ ! -x "${VENV_DIR}/bin/python" ]; then
    "${PYTHON_BIN}" -m venv "${VENV_DIR}"
fi

VENV_PY="${VENV_DIR}/bin/python"

if [ "${OFFLINE_INSTALL:-0}" = "1" ]; then
    echo "Running 100% offline installation from ${WHEELS_DIR} ..."
    if [ -f "${SCRIPT_DIR}/wheels-cachyos.sha256" ]; then
        echo "Verifying wheel SHA-256 checksums against wheels-cachyos.sha256..."
        (cd "${WHEELS_DIR}" && sha256sum -c "${SCRIPT_DIR}/wheels-cachyos.sha256")
    fi
    if [ -f "${SCRIPT_DIR}/requirements-cachyos.lock.txt" ]; then
        "${VENV_PY}" -m pip install --no-index --no-deps --find-links "${WHEELS_DIR}" -r "${SCRIPT_DIR}/requirements-cachyos.lock.txt"
    else
        "${VENV_PY}" -m pip install --no-index --find-links "${WHEELS_DIR}" paddlepaddle
        "${VENV_PY}" -m pip install --no-index --find-links "${WHEELS_DIR}" -r "${SCRIPT_DIR}/requirements-cachyos.txt"
    fi
else
    "${VENV_PY}" -m pip install --upgrade pip wheel setuptools
    echo "Installing PaddlePaddle CPU..."
    "${VENV_PY}" -m pip install paddlepaddle -i https://www.paddlepaddle.org.cn/packages/stable/cpu/
    echo "Installing PaddleOCR 3.8.0 [doc-parser] and accounting libraries..."
    "${VENV_PY}" -m pip install -r "${SCRIPT_DIR}/requirements-cachyos.txt"
    echo "Writing frozen lockfile..."
    "${VENV_PY}" -m pip freeze > "${SCRIPT_DIR}/requirements-cachyos.lock.txt"
    if [ "${DOWNLOAD_WHEELS:-0}" = "1" ]; then
        echo "Archiving offline wheels and SHA-256 manifest..."
        "${VENV_PY}" -m pip download -d "${WHEELS_DIR}" -r "${SCRIPT_DIR}/requirements-cachyos.lock.txt" \
            --extra-index-url https://www.paddlepaddle.org.cn/packages/stable/cpu/
        (cd "${WHEELS_DIR}" && sha256sum *.whl > "${SCRIPT_DIR}/wheels-cachyos.sha256")
    fi
fi

echo "Verifying imports..."
"${VENV_PY}" -c "import paddle, paddleocr, paddlex, openpyxl, pymupdf; print('paddle:', paddle.__version__, 'paddleocr:', paddleocr.__version__, 'paddlex:', paddlex.__version__)"
echo "CachyOS setup complete."
