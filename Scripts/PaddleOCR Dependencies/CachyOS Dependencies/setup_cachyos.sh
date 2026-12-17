#!/usr/bin/env bash
set -euo pipefail

# Reproducible isolated CachyOS (Arch Linux) environment setup for Money and Accounting
# Keeps all Python packages inside CachyOS Dependencies/.venv and shares pretrained models
# from ../Models/PP-OCR and ../Models/PaddleOCR-VL.

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
VENV_DIR="${SCRIPT_DIR}/.venv"
WHEELS_DIR="${SCRIPT_DIR}/wheels"
PYTHON_BIN="${PYTHON_BIN:-python3}"
PYTHON_STANDALONE_TAR="${PYTHON_STANDALONE_TAR:-}"
STANDALONE_DIR="${SCRIPT_DIR}/.python311-runtime"

echo "=== Money and Accounting — CachyOS Dependency Setup ==="
echo "Target venv: ${VENV_DIR}"

if [ -n "${PYTHON_STANDALONE_TAR}" ]; then
    if [ ! -f "${PYTHON_STANDALONE_TAR}" ]; then
        echo "ERROR: PYTHON_STANDALONE_TAR not found: ${PYTHON_STANDALONE_TAR}" >&2
        exit 1
    fi
    if [ ! -x "${STANDALONE_DIR}/python/bin/python3.11" ]; then
        mkdir -p "${STANDALONE_DIR}"
        tar -xzf "${PYTHON_STANDALONE_TAR}" -C "${STANDALONE_DIR}"
    fi
    PYTHON_BIN="${STANDALONE_DIR}/python/bin/python3.11"
fi

if ! command -v "${PYTHON_BIN}" >/dev/null 2>&1 && [ ! -x "${PYTHON_BIN}" ]; then
    echo "ERROR: ${PYTHON_BIN} not found. Supply PYTHON_BIN=python3.11 or PYTHON_STANDALONE_TAR=<path>/cpython-3.11.9+20240814-x86_64-unknown-linux-gnu-install_only.tar.gz." >&2
    exit 1
fi

PY_VER="$("${PYTHON_BIN}" -c 'import sys; print(f"{sys.version_info.major}.{sys.version_info.minor}")')"
echo "Detected Python ${PY_VER}"
case "${PY_VER}" in
    3.9|3.10|3.11|3.12|3.13) ;;
    *)
        echo "ERROR: PaddlePaddle 3.4.0 / PaddleOCR 3.8.0 requires Python 3.9–3.13 (detected ${PY_VER})." >&2
        echo "Use preserved Python 3.11.9 runtime via PYTHON_STANDALONE_TAR or build from Python-3.11.9.tar.xz." >&2
        exit 1
        ;;
esac

mkdir -p "${WHEELS_DIR}"

if [ ! -x "${VENV_DIR}/bin/python" ]; then
    "${PYTHON_BIN}" -m venv "${VENV_DIR}"
fi

VENV_PY="${VENV_DIR}/bin/python"

if [ "${OFFLINE_INSTALL:-0}" = "1" ]; then
    echo "Running 100% offline installation from ${WHEELS_DIR} ..."
    if [ "${PY_VER}" != "3.11" ]; then
        echo "ERROR: Offline wheels in ${WHEELS_DIR} target CPython 3.11 (cp311); detected Python ${PY_VER}." >&2
        exit 1
    fi
    if [ -f "${SCRIPT_DIR}/wheels-cachyos.sha256" ]; then
        echo "Verifying wheel SHA-256 checksums against wheels-cachyos.sha256..."
        (cd "${WHEELS_DIR}" && sha256sum -c "${SCRIPT_DIR}/wheels-cachyos.sha256")
    fi
    if [ -f "${SCRIPT_DIR}/requirements-cachyos.lock.txt" ]; then
        "${VENV_PY}" -m pip install --no-index --find-links "${WHEELS_DIR}" pip==26.3.1 setuptools==84.2.1 wheel==0.48.0
        "${VENV_PY}" -m pip install --no-index --find-links "${WHEELS_DIR}" -r "${SCRIPT_DIR}/requirements-cachyos.lock.txt"
    else
        "${VENV_PY}" -m pip install --no-index --find-links "${WHEELS_DIR}" paddlepaddle==3.4.0
        "${VENV_PY}" -m pip install --no-index --find-links "${WHEELS_DIR}" -r "${SCRIPT_DIR}/requirements-cachyos.txt"
    fi
    "${VENV_PY}" -m pip check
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
