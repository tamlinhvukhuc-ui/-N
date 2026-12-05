"""Ghi đầy đủ tên giải theo yêu cầu (05/12/2026):
"Thiên Linh Tranh Vũ" Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng Lần thứ I Năm 2026.
Không đổi hashtag (#ThienLinhTranhVu2026) và lời kêu gọi được trích nguyên văn bằng chữ in hoa."""
import re
FULL='"Thiên Linh Tranh Vũ" Giải Lân Sư Rồng Trường Đại học FPT Hà Nội Mở rộng Lần thứ I Năm 2026'
FULL_UP='"THIÊN LINH TRANH VŨ" GIẢI LÂN SƯ RỒNG TRƯỜNG ĐẠI HỌC FPT HÀ NỘI MỞ RỘNG LẦN THỨ I NĂM 2026'
A,B='\x00TLTV\x00','\x00TLTVUP\x00'
Q='["“”]?'
NAME='(?:Thiên Linh Tranh Vũ|THIÊN LINH TRANH VŨ)'
LONG=(r'(?:(?:[Gg]iải|GIẢI)(?: đấu)? )?(?:Giải Lân Sư Rồng )?'+Q+NAME+Q+r'\s*(?:\\\||\||[-–])\s*'
      r'(?:Giải|GIẢI) (?:Lân Sư Rồng|LÂN SƯ RỒNG) (?:Trường Đại học FPT Hà Nội|TRƯỜNG ĐẠI HỌC FPT HÀ NỘI) '
      r'(?:Mở rộng|MỞ RỘNG) (?:lần thứ|Lần thứ|LẦN THỨ) I (?:năm|Năm|NĂM) 2026["”]?')
def apply(s):
    s=s.replace('sẵn sàng tham gia Thiên Linh Tranh Vũ"','sẵn sàng tham gia \x01T1"').replace('sẵn sàng tham gia THIÊN LINH TRANH VŨ"','sẵn sàng tham gia \x01T2"')
    s=re.sub(LONG,A,s)
    s=re.sub(r'(?:GIẢI|SỰ KIỆN) [“"]THIÊN LINH TRANH VŨ[”"]',B,s)
    s=re.sub(r'(?:[Gg]iải|GIẢI) ["“]?THIÊN LINH TRANH VŨ["”]?',A,s)
    s=re.sub(r'(?:(?:[Gg]iải|GIẢI)(?: đấu| LSR| Lân Sư Rồng)? |[Ss]ự kiện )?["“]?Thiên Linh Tranh Vũ["”]?(?: 2026(?!\d))?',A,s)
    s=s.replace(A,FULL).replace(B,FULL_UP)
    return s.replace('\x01T1','Thiên Linh Tranh Vũ').replace('\x01T2','THIÊN LINH TRANH VŨ')
