#!/usr/bin/env bash
# One-time environment setup for slides-translate.
# Python 3.13 on macOS. Creates .venv in the repo root.
set -euo pipefail
cd "$(dirname "$0")"

python3 -m venv .venv
./.venv/bin/pip install --upgrade pip
./.venv/bin/pip install -r requirements.txt

./.venv/bin/python - <<'PY'
import pptx, lxml, pdfplumber, pdfminer, pypdfium2, PIL
print("python-pptx", pptx.__version__)
print("pdfplumber", pdfplumber.__version__)
print("Pillow", PIL.__version__)
print("slides-translate venv: OK")
PY
echo "venv ready: ./.venv"
