#!/usr/bin/env bash
# Gộp các chương trong docs/production-book/ và xuất ra .docx.
# Cần: pandoc, python3, python-docx. Chạy từ thư mục gốc của kho: bash src/production-book/build.sh
set -euo pipefail
D=docs/production-book
T=$(mktemp -d)
python3 -I src/production-book/merge.py "$D" "$T/docx_src.md"
pandoc "$T/docx_src.md" -f markdown-yaml_metadata_block -t docx -o "$T/raw.docx"
python3 -I src/production-book/style.py "$T/raw.docx" "$D/production-book-tam-linh-vu-khuc.docx"
rm -rf "$T"
echo "Đã xuất $D/production-book-tam-linh-vu-khuc.docx"
