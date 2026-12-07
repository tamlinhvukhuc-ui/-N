# FINAL REPORT – TỔNG (TIẾNG VIỆT)

Bản ghép Phần đầu, Chương I–VI, Tài liệu tham khảo và Phụ lục từ Google Doc FINAL REPORT (bản xuất 07/12/2026). Đã dàn trang theo GRA497:

- Times New Roman 12pt; tiêu đề 16/14/13/12pt; lề 2,54 cm; giãn dòng đôi; thân bài căn đều, tiêu đề căn trái.
- Bảng giữ cỡ 11pt, giãn dòng đơn. Mục lục và danh mục cũng giãn dòng đơn, để còn đọc được.
- Đánh số lại theo thứ tự: 72 hình, 87 bảng. Tham chiếu "Hình/Bảng N" trong bài sửa theo số mới. Bảng đối chiếu số cũ → mới ở `doi-so-hinh-bang.json`.
- Có mục lục (cấp 1–3), danh mục hình và danh mục bảng, đều có số trang và liên kết.

## Những điểm cần biết

- Ảnh ở Chương IV và một số chỗ khác vẫn là đường dẫn Drive ("ảnh 4.jpg"…) như bản gốc, chưa chèn ảnh thật.
- Trang bìa: hai chip trắng (bản sao template FPTU, "Untitled design.png") đã bỏ. Logo và Giấy xác nhận được chèn ảnh thật.
- Thêm hai tiêu đề: "4.5 Vấn đề phát sinh và cách xử lý" và "TÀI LIỆU THAM KHẢO".
- Chú thích "Hình 1. Mục đích ngắn hạn Mục đích dài hạn…" (bản gốc bị dính) đã tách thành chú thích và nhãn "Mục đích dài hạn (sau tháng 12/2026)".
- Chương VI: đề mục chỉ đến cấp 3 (ví dụ 6.1.2). Các mục cấp 4 cũ (6.1.1.1…, 6.3.1.x, 6.3.2.x) chuyển thành gạch đầu dòng in đậm; gạch đầu dòng bên trong lùi thành cấp 2.
- Email và hotline trong mẫu chân bài đã ẩn.
- Phụ lục còn câu "Bảng 10 (mục 2.4.2)" chưa đổi số, vì bản gốc không có Bảng 10. [CẦN XÁC NHẬN DỮ LIỆU]: bảng khảo sát ở 2.4.2 hiện là Bảng 6.
- Bản này **chưa sửa** các lỗi nội dung trong `../soat-loi-ban-drive-lan-3.md`.

## Dựng lại

`src/final-report/tong-tieng-viet/`: `step1_trim.py` cắt phần tiếng Việt từ bản xuất docx. `build.py` dàn trang. `paginate.py` dò số trang từ PDF do LibreOffice xuất. Chạy hai lượt build → PDF → paginate, đến khi số trang không đổi.
