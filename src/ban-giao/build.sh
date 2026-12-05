#!/bin/bash
# Xuất biên bản bàn giao (kèm bộ tài liệu) ra Word: bash src/ban-giao/build.sh
set -e
R=$(cd "$(dirname "$0")/../.." && pwd); D=$R/docs/ban-giao; T=$(mktemp -d)
python3 - "$D/bien-ban-ban-giao.md" "$T/src.md" <<'PY'
import re,sys
s=open(sys.argv[1]).read(); n={'Bảng':0,'Hình':0}
def cap(m):
    n[m.group(1)]+=1
    return '::: {custom-style="Chú thích bảng"}\n'+f'{m.group(1)} {n[m.group(1)]}. {m.group(2)}'+'\n:::'
open(sys.argv[2],'w').write(re.sub(r'<<(Bảng|Hình)\|([^>]+)>>',cap,s))
PY
pandoc "$T/src.md" -f markdown-yaml_metadata_block -t docx -o "$T/raw.docx"
python3 -I "$R/src/final-report/style.py" "$T/raw.docx" "$T/styled.docx"
python3 - "$T/styled.docx" "$D/BIEN-BAN-BAN-GIAO-TAM-LINH-VU-KHUC.docx" <<'PY'
import sys
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_LINE_SPACING, WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
doc=Document(sys.argv[1])
for s in doc.styles:
    if s.type==1 and s.name.lower() in ('normal','body text','first paragraph','compact','heading 1','heading 2','heading 3','chú thích bảng'):
        s.paragraph_format.line_spacing_rule=WD_LINE_SPACING.ONE_POINT_FIVE
# Bảng tiêu ngữ và bảng chữ ký: không viền, không nền, căn giữa
for tbl in doc.tables:
    first=tbl.rows[0].cells[0].text
    if first.startswith('TRƯỜNG ĐẠI HỌC FPT') or first.startswith('ĐẠI DIỆN BÊN GIAO'):
        st=tbl._tbl.tblPr.find(qn('w:tblStyle'))
        if st is not None: tbl._tbl.tblPr.remove(st)
        b=tbl._tbl.tblPr.find(qn('w:tblBorders'))
        for e in b: e.set(qn('w:val'),'nil')
        for row in tbl.rows:
            for c in row.cells:
                for sh in c._tc.tcPr.findall(qn('w:shd')): c._tc.tcPr.remove(sh)
                for p in c.paragraphs:
                    p.alignment=WD_ALIGN_PARAGRAPH.CENTER
                    for r in p.runs: r.font.size=Pt(11 if first.startswith('TRƯỜNG') else 12)
doc.save(sys.argv[2])
PY
rm -rf "$T"; echo "Đã xuất $D/BIEN-BAN-BAN-GIAO-TAM-LINH-VU-KHUC.docx"
