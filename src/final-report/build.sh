#!/usr/bin/env bash
# Dựng lại FINAL REPORT theo bố cục 6 chương GRA497 từ bản PDF của nhóm.
# Cách chạy (từ gốc kho): bash src/final-report/build.sh "<đường dẫn FINAL REPORT.pdf>"
# Cần: python3, pdfplumber, pandoc, python-docx.
# Các bước: extract.py (tách chữ, bảng, hình theo trang) -> elements.py (gom thành đoạn, bảng, chú thích)
# -> sections.py (chia theo mục cũ) -> assemble.py (xếp theo spec.py, đánh số lại hình/bảng, thêm phần viết mới
# trong docs/final-report/phan-viet-moi) -> pandoc -> style.py (định dạng GRA497).
set -euo pipefail
PDF="$1"; S=src/final-report; D=docs/final-report
T=$(mktemp -d); mkdir -p "$T/w/sec" "$T/img2"
cp $S/*.py "$T/w/"
( cd "$T/w" && python3 extract.py "$PDF" blocks.json ../img2 && python3 elements.py blocks.json els.json >/dev/null && python3 assemble.py "$T/out" "$OLDPWD/$D/phan-viet-moi" )
rm -rf "$D/img"; cp -r "$T/out/img" "$D/"; cp "$T/out/final-report-tam-linh-vu-khuc.md" "$D/"
sed 's/<br>/⏎/g' "$D/final-report-tam-linh-vu-khuc.md" > "$T/src.md"
( cd "$D" && pandoc "$T/src.md" -f markdown-yaml_metadata_block -t docx -o "$T/raw.docx" )
python3 -I $S/style.py "$T/raw.docx" "$D/final-report-tam-linh-vu-khuc.docx"
rm -rf "$T"; echo "Đã xuất $D/final-report-tam-linh-vu-khuc.docx"
