# PaddleOCR-VL Shared Pretrained Models

Local, offline, OS-independent pretrained inference weights used by `Scripts/Transaction.py` (shared between Windows and CachyOS).

- **Layout Analysis**: `PP-DocLayoutV4`
- **Vision-Language Recognizer**: `PaddleOCR-VL-1.8-0.9B` (0.9B VLM, 109 languages including English, Arabic, Malay, and Urdu)
- **Upstream Source**: `PaddlePaddle/PaddleOCR` `v3.8.0` / `https://huggingface.co/PaddlePaddle/PaddleOCR-VL-1.8` (`Apache-2.0`)

Large binary weight files are intentionally git-ignored (`.gitignore`) and stored locally; `manifest.json` records the exact local model inventory.
