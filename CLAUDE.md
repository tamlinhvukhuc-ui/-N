# Quy tắc chung cho mọi phiên

- Trả lời bằng tiếng Việt.
- Không dùng chữ "di sản" trong tên các hạng mục nội dung.
- Máy chạy của mỗi phiên là tạm thời: làm xong phần nào thì commit và push lên GitHub phần đó, để phiên khác và máy khác thấy được.
- Yêu cầu (03/12/2026): xong mỗi lệnh thì tự động commit và push thẳng lên nhánh `main` của kho tổng này, không cần hỏi lại. Việc sửa trực tiếp trên Google Drive (Docs, Sheets) thì ghi lại nội dung đã sửa vào `docs/nhat-ky/` rồi push.
- Trước khi bắt đầu, chạy `git pull` để lấy thay đổi từ các phiên khác.
- Tài liệu, ghi chú để trong `docs/`; mã nguồn để trong `src/`.

## Tài liệu dự án trên Google Drive
- Bản sao Docs, Sheets, Word và PDF của folder Drive dự án nằm trong `docs/drive/`, giữ nguyên cấu trúc thư mục trên Drive. Đọc `docs/drive/README.md` trước: file này ghi định dạng và danh sách các PDF lớn chưa có trong kho.
- Trang đã quyết định (03/12/2026) giữ kho public và upload toàn bộ tài liệu, kể cả file có thông tin nhân sự.
- Bản gốc mới nhất vẫn ở trên Drive. Khi cần bản mới thì đọc từ Drive bằng Google Drive connector rồi cập nhật lại `docs/drive/`.
- Google Doc **"[CLAUDE] MỤC LỤC DRIVE – TAM LINH VŨ KHÚC"** (tìm bằng `title contains 'MỤC LỤC DRIVE'`) có tóm tắt dự án và nội dung chính của từng file.
