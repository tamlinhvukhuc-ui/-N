# Số liệu kênh Tam Linh Vũ Khúc

File xuất từ công cụ thống kê của Facebook và TikTok, tải lên ngày 04/12/2026.

## TikTok – `tiktok/`
- `Overview_2026-09-29_1796220605_tamlinhvukhuc.zip`: file gốc tải từ TikTok Analytics.
- `Overview.csv`: file giải nén từ zip. Có số liệu theo ngày từ 29/09/2026: Video Views, Profile Views, Likes, Comments, Shares. Ngày ghi bằng tiếng Việt, ví dụ "9 tháng Mười".

- `Overview_2025-12-03_1796226475_tamlinhvukhuc.zip`: bản xuất mới hơn, 365 ngày từ 03/12/2025 đến 02/12/2026 (ngày ghi bằng tiếng Anh). Vẫn là số liệu theo ngày của cả kênh, không có từng video.
- `Content_tamlinhvukhuc.zip` và `Content.csv`: file TikTok Studio theo **từng video**, 15 video đăng từ 07/10 đến 21/11/2026 (tên video, link, ngày đăng, lượt xem, thích, bình luận, chia sẻ). Có thể thiếu các video trước 07/10 và trailer phim 31/10.
- `phan-loai-pillar.csv`: 15 video trên, đã xếp theo content pillar.
- `danh-sach-video-tu-anh-chup.csv`: danh sách **53 video** chép lại từ ảnh chụp TikTok Studio (04/12/2026), kèm lượt xem và content pillar. Đây là nguồn dùng cho mục 6.3.2 Production Book. TikTok Studio ghi 55 bài, nên có thể thiếu 2 bài.

## Facebook – `facebook/`
- `Sep-25-2026_Dec-04-2026_1703204077817563.csv`: file xuất từ Meta Business Suite cho Trang "TAM LINH VŨ KHÚC", từ 25/09 đến 04/12/2026. Có số liệu theo ngày: lượt tương tác của người dùng và các loại phản hồi tiêu cực (ẩn bài, báo spam, bỏ thích Trang…). Trong cả giai đoạn không có phản hồi tiêu cực nào.
- `Nov-06-2026_Dec-03-2026_bai-viet.csv`: file xuất từ Meta Business Suite theo **từng bài viết** (63 bài) của Trang "TAM LINH VŨ KHÚC", đăng từ 06/11 đến 03/12/2026. Có tiêu đề, loại bài, giờ đăng, link, lượt xem, tương tác, lượt chia sẻ.
- `Jul-01-2026_Dec-04-2026_bai-viet-day-du.csv`: file Meta theo **từng bài viết**, đầy đủ từ bài đầu tiên (19/09) đến 04/12/2026, 114 dòng (112 bài và 2 lần đổi ảnh bìa). Giờ đăng theo giờ Thái Bình Dương (chậm hơn giờ Việt Nam 15 tiếng).
- `phan-loai-pillar-day-du.csv`: 114 dòng trên, đã xếp theo content pillar (dùng cho mục 6.3.1 Production Book).

## Kế hoạch
- `ke-hoach-theo-pillar-va-nen-tang.csv`: toàn bộ bài theo kế hoạch GĐ1–GĐ3, kèm nền tảng (Facebook / TikTok) và pillar. GĐ1–GĐ2 lấy từ cột "Nền tảng" của sheet "3. KẾ HOẠCH TRUYỀN THÔNG ONLINE" trên Drive (bản CSV trong `docs/drive/` thiếu cột này). Dùng để đếm số lượng kế hoạch cho mục 6.3.1 và 6.3.2.
