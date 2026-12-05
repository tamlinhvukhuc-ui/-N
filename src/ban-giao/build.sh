#!/bin/bash
# Xuất bộ tài liệu bàn giao ra Word: bash src/ban-giao/build.sh
set -e
R=$(cd "$(dirname "$0")/../.." && pwd); D=$R/docs/ban-giao; T=$(mktemp -d)
python3 - "$D/bo-tai-lieu-ban-giao.md" "$T/src.md" <<'PY'
import re,sys
s=open(sys.argv[1]).read(); n={'Bảng':0,'Hình':0}
def cap(m):
    n[m.group(1)]+=1
    return '::: {custom-style="Chú thích bảng"}\n'+f'{m.group(1)} {n[m.group(1)]}. {m.group(2)}'+'\n:::'
open(sys.argv[2],'w').write(re.sub(r'<<(Bảng|Hình)\|([^>]+)>>',cap,s))
PY
pandoc "$T/src.md" -f markdown-yaml_metadata_block -t docx -o "$T/raw.docx"
python3 -I "$R/src/final-report/style.py" "$T/raw.docx" "$T/styled.docx"
python3 - "$T/styled.docx" "$D/BO-TAI-LIEU-BAN-GIAO-TAM-LINH-VU-KHUC.docx" <<'PY'
import sys
from docx import Document
from docx.enum.text import WD_LINE_SPACING
doc=Document(sys.argv[1])
for s in doc.styles:
    if s.type==1 and s.name.lower() in ('normal','body text','first paragraph','compact','heading 1','heading 2','heading 3','chú thích bảng'):
        s.paragraph_format.line_spacing_rule=WD_LINE_SPACING.ONE_POINT_FIVE
doc.save(sys.argv[2])
PY
rm -rf "$T"; echo "Đã xuất $D/BO-TAI-LIEU-BAN-GIAO-TAM-LINH-VU-KHUC.docx"
