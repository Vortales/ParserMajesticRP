#!/bin/bash
# Сборка ultiparser 1.52 в standalone-папку через Nuitka.
set -e
cd "$(dirname "$0")"
python3 -m pip install --upgrade nuitka requests beautifulsoup4 python-docx lxml selenium pillow cryptography zstandard || true
python3 -m nuitka --standalone --enable-plugin=tk-inter \
  --include-package-data=docx --include-package-data=certifi \
  --include-package=requests --include-package=bs4 --include-package=docx \
  --include-package=lxml --include-package=PIL --include-package=selenium \
  --include-package=cryptography --assume-yes-for-downloads \
  --output-filename=ultiparser1.52.bin --output-dir=dist_nuitka ultiparser1.52.py
echo "[УСПЕХ] dist_nuitka/ultiparser1.52.dist/"
