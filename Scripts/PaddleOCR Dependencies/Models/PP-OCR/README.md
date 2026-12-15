# PP-OCR Shared Pretrained Models

Local, offline, OS-independent pretrained inference weights used by `Scripts/Raw.py` (shared between Windows and CachyOS).

- **Text Detection**: `PP-OCRv5_mobile_det` (~4.7 MB)
- **Text Recognition**: `PP-OCRv5_mobile_rec` (~16 MB)
- **Upstream Source**: `PaddlePaddle/PaddleOCR` `v3.8.0` (`Apache-2.0`)

Large binary weight files are intentionally git-ignored (`.gitignore`) and stored locally; `manifest.json` records the exact local model inventory.
