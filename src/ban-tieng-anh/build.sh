#!/bin/bash
# Xuất bản tiếng Anh một chương ra Word: bash src/ban-tieng-anh/build.sh chuong-02
set -e
R=$(cd "$(dirname "$0")/../.." && pwd); D=$R/docs/final-report/ban-tieng-anh; T=$(mktemp -d)
python3 "$R/src/ban-tieng-anh/build.py" "$D/$1.md" "$T/src.md"
pandoc "$T/src.md" --resource-path="$D" -f markdown-yaml_metadata_block -t docx -o "$T/raw.docx"
python3 -I "$R/src/final-report/style.py" "$T/raw.docx" "$D/$1-EN.docx"
echo "Đã xuất $D/$1-EN.docx"
