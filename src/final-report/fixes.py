# Sửa nội dung sau khi ghép, theo quyết định của nhóm. (chuỗi cũ, chuỗi mới, số lần phải gặp)
FIXES=[
# Lỗi gõ
('SMART,AI SWOT','SMART, SWOT',1),
# Cỡ mẫu khảo sát (biểu đồ Google Form: 225 câu trả lời)
('\\[tổng số phiếu hợp lệ\\] phiếu','225 phiếu',1),
# Kinh phí giải: 114.170.000 (04/12/2026)
('| Chuyên môn | Trọng tài | 12 | người | 1.200.000 | 18.000.000 |','| Chuyên môn | Trọng tài | 15 | người | 960.000 | 14.400.000 |',1),
# 15 trọng tài, giữ nguyên tổng 14.400.000 (960.000/người)
('| Trọng tài chuyên môn | 12 | Người | 1.200.000 VNĐ | Đã gồm thuế | 14.400.000 VNĐ |','| Trọng tài chuyên môn | 15 | Người | 960.000 VNĐ | Đã gồm thuế | 14.400.000 VNĐ |',1),
# Nguồn kinh phí giải
('Tổng nguồn kinh phí huy động được là 100.000.000 đồng; phần còn lại được nhóm cân đối từ các nguồn đóng góp khác.','Đối với giải "Thiên Linh Tranh Vũ" (114.170.000 đồng), Nhà trường và Chương trình Phát triển Cá nhân (PDP) Trường Đại học FPT hỗ trợ 49.500.000 đồng; phần còn lại (64.670.000 đồng) được cân đối từ nguồn tài trợ và ngân sách của Ban Tổ chức.',1),
# Chuỗi hint: 20/09 – 28/09
('Chuỗi hint và coming soon dự án | 25/09 – 29/09/2026 |','Chuỗi hint và coming soon dự án | 20/09 – 28/09/2026 |',1),
('bài hint đầu tiên ngày 19/09 đến ngày 04/12/2026','bài hint đầu tiên ngày 20/09 đến ngày 04/12/2026',1),
('117.770.000','114.170.000',2),
('Bằng chữ: Một trăm mười bảy triệu bảy trăm bảy mươi nghìn đồng.','Bằng chữ: Một trăm mười bốn triệu một trăm bảy mươi nghìn đồng.',1),
# Kết thúc Giai đoạn 1: 27/10
('Tam Linh Điểm Nhãn – 1/10 đến 23/10/2026','Tam Linh Điểm Nhãn – 1/10 đến 27/10/2026',1),
('Tam Linh Điểm Nhãn (01/10 – 23/10)','Tam Linh Điểm Nhãn (01/10 – 27/10)',1),
# Hé lộ giải: 08/11
('Hé lộ (07/11)','Hé lộ (08/11)',1),
('video hé lộ giải (07/11)','video hé lộ giải (08/11)',1),
# Cụm từ nhóm đã tránh
('- Kết quả: Xóa bỏ định kiến rằng Lân Sư Rồng chỉ là tiết mục lễ hội theo mùa','- Kết quả: Mang đến góc nhìn khác với suy nghĩ quen thuộc rằng Lân Sư Rồng chỉ là tiết mục lễ hội theo mùa',1),
('chiến dịch nâng cao nhận thức, sự trân trọng và gắn kết lâu dài','chiến dịch hướng tới sự hiểu biết, trân trọng và gắn kết lâu dài',1),
('Thái độ đối với hành vi – Thay đổi nhận thức của công chúng về Lân Sư Rồng, từ','Thái độ đối với hành vi – Giúp công chúng có thêm góc nhìn về Lân Sư Rồng, từ',1),
('góp phần xóa bỏ định kiến rằng bộ môn chỉ xuất hiện vào dịp lễ hội theo mùa','cho thấy bộ môn không chỉ xuất hiện vào dịp lễ hội theo mùa',1),
('Cách tiếp cận này không chỉ nâng cao nhận thức mà còn tác động đến thái độ','Cách tiếp cận này không chỉ cung cấp thông tin mà còn hướng tới thái độ',1),
('Cần tái định vị bộ môn là nghệ thuật – thể thao','Cần giới thiệu rõ hơn Lân Sư Rồng như một bộ môn nghệ thuật – thể thao',1),
('Tôn vinh những người truyền lửa, góp phần xóa bỏ định kiến về bộ môn.','Tôn vinh những người truyền lửa, mang đến góc nhìn đầy đủ hơn về bộ môn.',1),
('góp phần xóa bỏ định kiến cho rằng Lân Sư Rồng chỉ là tiết mục lễ hội theo mùa','cho thấy Lân Sư Rồng không chỉ là tiết mục lễ hội theo mùa',1),
('nhằm nâng cao nhận thức về bộ môn','nhằm giúp công chúng hiểu thêm về bộ môn',1),
('Thu hút sự chú ý và nâng cao nhận thức của giới trẻ về Lân Sư Rồng.','Thu hút sự chú ý và giúp giới trẻ hiểu thêm về Lân Sư Rồng.',1),
# --- Số liệu khảo sát: đối chiếu với biểu đồ Google Form (225 câu trả lời)
('chỉ 7,1% xem đây là môn thể thao có hệ thống thi đấu.','chỉ khoảng 1,3% chọn "môn thể thao đấu giải" (7,1% là tỷ lệ chọn "nghệ thuật đường phố").',2),
('73,2% người trẻ liên tưởng Lân Sư Rồng với Trung Thu','73,3% người trả lời liên tưởng Lân Sư Rồng với Trung Thu',1),
('49,8% hứng thú với video cinematic, 31,7% với phim tài liệu ngắn; 43,7%','50% hứng thú với video cinematic, 31,5% với phim tài liệu ngắn; 43,9%',1),
('73,2% liên tưởng bộ môn với Trung Thu, 36,2% với lễ hội truyền thống, 27,2%','73,3% liên tưởng bộ môn với Trung Thu, 36,4% với lễ hội truyền thống, 27,6%',1),
('45,2% "có thể tham gia", 21,5% "rất sẵn sàng"','45,5% "có thể tham gia", 21,4% "rất sẵn sàng"',1),
('46,2% chọn hoạt động trải nghiệm là yếu tố kết nối','46,4% chọn hoạt động trải nghiệm là yếu tố kết nối',1),
('văn hóa lễ hội (42%) hoặc nghệ thuật dân gian (38,8%)','văn hóa lễ hội (42,2%) hoặc nghệ thuật dân gian (38,7%)',1),
('42,9% cho rằng "chưa có nhiều hoạt động trải nghiệm", 18,8%','42,7% cho rằng "chưa có nhiều hoạt động trải nghiệm", 19,1%',1),
('42,9% cho rằng "chưa có nhiều hoạt động trải nghiệm", 46,2%','42,7% cho rằng "chưa có nhiều hoạt động trải nghiệm", 46,4%',1),
('66,7% sẵn sàng hoặc có thể tham gia','66,9% rất sẵn sàng hoặc có thể tham gia',1),
('73,7% người trả lời cho biết TikTok','73,8% người trả lời cho biết TikTok',1),
('TikTok là nền tảng dùng nhiều nhất (73,7%), tiếp theo Facebook (18,3%); 95,1% tiếp cận nội dung văn hóa qua video ngắn; Podcast 10,7%, Comic 8,5%, Event 6,7%','TikTok là nền tảng dùng nhiều nhất (73,8%), tiếp theo Facebook (18,2%); 95,1% tiếp cận nội dung văn hóa qua video ngắn; Podcast 10,7%, Comic 8,9%, Event/Workshop 6,7%',1),
('73,2% nghĩ đến Trung Thu, 36,2% lễ hội truyền thống, 27,2% Tết','73,3% nghĩ đến Trung Thu, 36,4% lễ hội truyền thống, 27,6% Tết',1),
('52,2% đánh giá giới trẻ quan tâm ở mức “bình thường”, 23,7%','52,4% đánh giá giới trẻ quan tâm ở mức “bình thường”, 23,6%',1),
('42,9% cho rằng “chưa có nhiều hoạt động trải nghiệm”; 18,8% thấy nội dung khó tiếp cận; 9,4% thấy','42,7% cho rằng “chưa có nhiều hoạt động trải nghiệm”; 24% cho rằng bộ môn ít xuất hiện trên mạng xã hội; 19,1% thấy nội dung khó tiếp cận; 9,3% thấy',1),
('42% xếp vào văn hóa lễ hội, 38,8% nghệ thuật dân gian; chỉ 7,1% xem là môn thể thao có hệ thống thi đấu','42,2% xếp vào văn hóa lễ hội, 38,7% nghệ thuật dân gian, 10,7% biểu diễn sân khấu, 7,1% nghệ thuật đường phố; chỉ khoảng 1,3% chọn “môn thể thao đấu giải”',1),
('49,8% hứng thú với video cinematic, 31,7% phim tài liệu ngắn; 43,7% muốn kết hợp truyền thống và hiện đại, 24,8% phong cách Gen Z','50% hứng thú với video cinematic, 31,5% phim tài liệu ngắn; 43,9% muốn kết hợp truyền thống và hiện đại, 24,7% phong cách Gen Z',1),
('45,2% “có thể tham gia”, 21,5% “rất sẵn sàng”','45,5% “có thể tham gia”, 21,4% “rất sẵn sàng”',1),
('46,2% chọn hoạt động trải nghiệm; 21,3% hình ảnh hiện đại','46,4% chọn hoạt động trải nghiệm; 21,2% hình ảnh hiện đại',1),
('(170 câu trả lời)','(171 câu trả lời)',1),
('(162 câu trả lời)','(163 câu trả lời)',1),
# --- Chú thích bảng bị dính câu văn phía sau; dòng tổng bị tách đôi
('"Thiên Linh Tranh Vũ" Các rủi ro có thể phát sinh trong quá trình tổ chức giải và phương án xử lý tương ứng được trình bày như sau:\n:::','"Thiên Linh Tranh Vũ"\n:::\n\nCác rủi ro có thể phát sinh trong quá trình tổ chức giải và phương án xử lý tương ứng được trình bày như sau:',1),
('"Thiên Linh Tranh Vũ" Bằng chữ: Một trăm mười bốn triệu một trăm bảy mươi nghìn đồng.\n:::','"Thiên Linh Tranh Vũ"\n:::\n\nBằng chữ: Một trăm mười bốn triệu một trăm bảy mươi nghìn đồng.',1),
('truyền thông online Ghi chú: các hạng mục thiết kế, content, quay phim và dựng video do thành viên nhóm dự án trực tiếp thực hiện nên không phát sinh chi phí thuê ngoài.\n:::','truyền thông online\n:::\n\nGhi chú: các hạng mục thiết kế, content, quay phim và dựng video do thành viên nhóm dự án trực tiếp thực hiện nên không phát sinh chi phí thuê ngoài.',1),
('| TỔNG KINH PHÍ HOẠT ĐỘNG TRUYỀN |  |  |  |  |  | 25.437.400 |\n| THÔNG ONLINE |  |  |  |  |  |  |','| TỔNG KINH PHÍ HOẠT ĐỘNG TRUYỀN THÔNG ONLINE |  |  |  |  |  | 25.437.400 |',1),
# --- Số liệu nhóm cung cấp 05/12/2026
('Chiến dịch tiếp cận khoảng \\[số\\] người dùng, tạo ra 621.763 lượt xem (tính đến ngày 24/11/2026), 30.000 lượt tương tác và hơn 150 nội dung do người dùng tự tạo (UGC).','Tính đến ngày 24/11/2026, chiến dịch tạo ra 621.763 lượt xem, 30.000 lượt tương tác và hơn 210 nội dung do người dùng tự tạo (UGC). Meta Business Suite hiện không còn cung cấp chỉ số lượt tiếp cận (reach) cho trang, nên báo cáo dùng lượt xem làm chỉ số độ phủ.',1),
('| Phát hành | Giai đoạn 2 (24/10– 06/11/2026) |','| Phát hành | Giai đoạn 2 (28/10 – 06/11/2026); poster phim đăng từ 24/10/2026 |',1),
('- GĐ2 – Tam Linh Bách Luyện (24/10 – 06/11): poster phim (24/10),','- GĐ2 – Tam Linh Bách Luyện (28/10 – 06/11), tính cả các nội dung mở màn cho phim và booth đăng từ 24/10: poster phim (24/10),',1),
('Tuy nhiên, số bài dự thi không đạt mục tiêu tối thiểu 30 bài:','Tuy nhiên, cuộc thi chỉ nhận được 15 bài dự thi, không đạt mục tiêu tối thiểu 30 bài:',1),
('cùng 01 đoàn biểu diễn khai mạc. Công tác vận hành gồm 80 nhân sự BTC, 15 trọng tài chuyên môn và khu vực khán đài được bố trí 300 ghế ngồi.','cùng 01 đoàn biểu diễn khai mạc, với tổng cộng 245 vận động viên. Công tác vận hành gồm 80 nhân sự BTC, 15 trọng tài chuyên môn và khu vực khán đài được bố trí 300 ghế ngồi. Ước tính có khoảng 500 khán giả đến theo dõi, số ghế bố trí không đủ chỗ ngồi.',1),
('Khu vực khán giả chỉ bố trí 150 ghế ngồi trong khi lượng sinh viên','Khu vực khán giả chỉ bố trí 300 ghế ngồi trong khi lượng sinh viên',1),
('- Truyền thông trực tiếp tại Booth “Tam Linh Kỳ Nguyện” \\[Hàng ảnh trên — 4 ảnh ngang nhỏ + 1 ảnh lớn bên phải\\]\n- 4 ảnh nhỏ: Sinh viên','- Truyền thông trực tiếp tại Booth “Tam Linh Kỳ Nguyện”: trong hai ngày, booth thu được 500 lời chúc gửi các đoàn.\n- Hoạt động tại booth: sinh viên',1),
('- 1 ảnh lớn bên phải: Cụm ấn phẩm','- Ấn phẩm trưng bày: cụm ấn phẩm',1),
('Sinh viên và giảng viên ghé booth viết lời chúc gửi đến các đoàn, check-in','Sinh viên và giảng viên ghé booth viết lời chúc gửi đến các đoàn (tổng cộng 500 lời chúc), check-in',1),
('| Fanpage Facebook, TikTok | 07/11/2026 |','| Fanpage Facebook, TikTok | 08/11/2026 |',1),
# --- Phỏng vấn FCOC: đối chiếu với bản gỡ băng
('Phó chủ nhiệm Nguyễn Thế Đức, thành viên Tuấn Phong |','Phó chủ nhiệm Nguyễn Thế Đức, thành viên Tuấn Phong và một thành viên chưa ghi tên trong bản ghi (4 người) |',1),
('- Niềm tự hào: không chỉ đến từ tiếng vỗ tay mà từ khoảnh khắc “chinh phục được chính mình” khi làm chủ chiếc đầu lân và thực hiện thành công kỹ thuật khó.','- Niềm tự hào: một thành viên chia sẻ việc tập thể lực đến lúc nhấc được chiếc đầu lân và làm được động tác khiến bạn “rất hạnh phúc”; khoảnh khắc tự hào nhất là khi biểu diễn dịp Trung Thu, mọi người đứng dậy vỗ tay.',1),
('- Tình anh em và truyền nghề: CLB đang thưa thành viên, việc huấn luyện gặp khó khăn; ban chuyên môn','- Tình anh em và truyền nghề: theo thành viên Tuấn Phong, CLB đang thưa thành viên, việc huấn luyện yếu hơn trước; ban chuyên môn',1),
('- Về thế hệ trẻ: anh Nguyễn Thế Đức nhận định Gen Z có thể lực tốt nhưng một bộ phận tham gia vì sở thích nhất thời, chưa bền bỉ như thế hệ trước.','- Về thế hệ trẻ: anh Nguyễn Thế Đức nhận định Gen Z có thể lực tốt nhưng một bộ phận tham gia vì sở thích, trải nghiệm, chưa có nhiều đam mê và cống hiến. Một thành viên khác cho rằng Gen Z, Gen Alpha đón nhận bộ môn qua hình ảnh, video trên mạng xã hội với thái độ tích cực, cởi mở.\n- Truyền thống và hiện đại: anh Nguyễn Sỹ Long cho rằng điều quan trọng là “mang được giá trị bản sắc của Lân Sư Rồng cho xã hội”; thành viên Tuấn Phong nhắn người trẻ “tiếp tục giữ lửa cho truyền thống” và đến với bộ môn “một cách đam mê nhất”.',1),
# Vai trò đối tác (05/12/2026): PDP là Chương trình; FCOC đồng hành xuyên suốt; Tứ Kỳ bảo trợ chuyên môn toàn dự án; 09 đơn vị bảo trợ truyền thông; FU Photography chỉ bảo trợ hình ảnh cho giải
('Phòng Phát triển Cá nhân (PDP)', 'Chương trình Phát triển Cá nhân (PDP)', 3),
('| Đối tác chuyên môn nòng cốt:⏎Ban chuyên môn', '| Đơn vị đồng hành xuyên suốt dự án:⏎Ban chuyên môn', 1),
('Dự án có FCOC đồng hành chuyên môn, Đoàn Thanh niên', 'Dự án có FCOC đồng hành xuyên suốt, Đoàn Thanh niên', 1),
('| Kênh đối tác | - Đơn vị bảo trợ truyền thông và hình ảnh: Giải Trí Văn Hóa, Youth+, Đoàn Lân Sư Rồng Nhân Nghĩa Đường và CLB FU Photography.⏎- Đơn vị bảo trợ chuyên môn: Đoàn Lân Sư Rồng Tứ Kỳ – Hà Nội.⏎- Các đoàn Lân Sư Rồng hỗ trợ truyền thông: Đoàn Lân Sư Rồng Nhơn Nghĩa Đường, Tứ Câu Đà Nẵng, Long Nghĩa Đường, Tứ Kỳ Hà Nội, Quang Châu Đường, Hoàng Thư; cùng 19 đoàn tham gia giải chia sẻ thông tin qua nhóm cộng đồng.⏎- Kênh đồng hành: fanpage FPTU Cóc Gia Đường Club,', '| Kênh đối tác | - Đơn vị bảo trợ truyền thông: Đoàn Lân Sư Rồng Nhơn Nghĩa Đường Việt Nam (TP. Hồ Chí Minh), Đoàn Lân Sư Rồng Long Nghĩa Đường (tỉnh Thái Nguyên), Đoàn Lân Sư Rồng Tứ Câu (TP. Đà Nẵng), Đoàn Lân Sư Rồng Tứ Kỳ Hà Nội, Đoàn Lân Sư Rồng Hoàng Thư Đà Nẵng, Đoàn Nghệ thuật Lân Sư Rồng Quang Châu Đường, Câu lạc bộ võ thuật Lân Sư Rồng Nhân Nghĩa Đường, Trang thông tin điện tử tổng hợp Giải trí Văn Hóa và Youth+.⏎- Đơn vị bảo trợ hình ảnh cho giải: CLB FU Photography.⏎- Đơn vị bảo trợ chuyên môn toàn dự án: Đoàn Lân Sư Rồng Tứ Kỳ – Hà Nội.⏎- 19 đoàn tham gia giải chia sẻ thông tin qua nhóm cộng đồng.⏎- Kênh đồng hành: fanpage FPTU Cóc Gia Đường Club (đơn vị đồng hành xuyên suốt dự án),', 1),
('| Đơn vị bảo trợ | - Bảo trợ truyền thông: Giải Trí Văn Hóa, Youth+, Đoàn Lân Sư Rồng Nhân Nghĩa Đường. |', '| Đơn vị bảo trợ | - Bảo trợ truyền thông: Đoàn Lân Sư Rồng Nhơn Nghĩa Đường Việt Nam (TP. Hồ Chí Minh), Đoàn Lân Sư Rồng Long Nghĩa Đường (tỉnh Thái Nguyên), Đoàn Lân Sư Rồng Tứ Câu (TP. Đà Nẵng), Đoàn Lân Sư Rồng Tứ Kỳ Hà Nội, Đoàn Lân Sư Rồng Hoàng Thư Đà Nẵng, Đoàn Nghệ thuật Lân Sư Rồng Quang Châu Đường, Câu lạc bộ võ thuật Lân Sư Rồng Nhân Nghĩa Đường, Trang thông tin điện tử tổng hợp Giải trí Văn Hóa và Youth+. |\n|  | - Bảo trợ hình ảnh cho giải: CLB FU Photography. |', 1),
('| 3 | FPTU Cóc Gia Đường Club và Đoàn Lân Sư Rồng Tứ Kỳ – Hà Nội | Đồng tổ chức và bảo trợ chuyên môn |', '| 3 | FPTU Cóc Gia Đường Club (đơn vị đồng hành xuyên suốt dự án) và Đoàn Lân Sư Rồng Tứ Kỳ – Hà Nội (bảo trợ chuyên môn toàn dự án) | Đồng tổ chức giải và bảo trợ chuyên môn |', 1),
('| 5 | Đơn vị bảo trợ truyền thông và hình ảnh (Giải Trí Văn Hóa, Youth+, Lân Sư Rồng Nhân Nghĩa Đường, CLB FU Photography) |', '| 5 | 09 đơn vị bảo trợ truyền thông (07 đoàn, CLB Lân Sư Rồng; Giải trí Văn Hóa; Youth+) và CLB FU Photography (bảo trợ hình ảnh cho giải) |', 1),
('- Đơn vị bảo trợ truyền thông và hình ảnh (giới thiệu trên fanpage ngày 11/10): Giải Trí Văn Hóa và Youth+', '- Đơn vị bảo trợ truyền thông và bảo trợ hình ảnh (giới thiệu trên fanpage ngày 11/10): Trang thông tin điện tử tổng hợp Giải trí Văn Hóa và Youth+', 1),
('CLB FU Photography bảo trợ hình ảnh, ghi hình tại giải (22/11).', 'CLB FU Photography bảo trợ hình ảnh riêng cho giải, ghi hình tại giải (22/11).', 1),
('- Các đoàn Lân Sư Rồng bảo trợ truyền thông (10/10 – 19/10): FPTU Cóc Gia Đường Club, Đoàn Lân Sư Rồng Nhơn Nghĩa Đường Việt Nam, Tứ Câu Đà Nẵng và Tứ Kỳ – Hà Nội (giới thiệu ngày 10/10); Hoàng Thư Đà Nẵng (13/10), Quang Châu Đường (14/10), CLB Võ thuật Lân Sư Rồng Nhân Nghĩa Đường (18/10) và Long Nghĩa Đường. Đoàn Tứ Kỳ – Hà Nội đồng thời là đơn vị bảo trợ chuyên môn (giới thiệu ngày 19/10).', '- Các đoàn, CLB Lân Sư Rồng bảo trợ truyền thông (10/10 – 19/10): Đoàn Lân Sư Rồng Nhơn Nghĩa Đường Việt Nam (TP. Hồ Chí Minh), Tứ Câu (TP. Đà Nẵng) và Tứ Kỳ Hà Nội (giới thiệu ngày 10/10, cùng FPTU Cóc Gia Đường Club – đơn vị đồng hành xuyên suốt dự án); Hoàng Thư Đà Nẵng (13/10), Đoàn Nghệ thuật Lân Sư Rồng Quang Châu Đường (14/10), Câu lạc bộ võ thuật Lân Sư Rồng Nhân Nghĩa Đường (18/10) và Long Nghĩa Đường (tỉnh Thái Nguyên). Đoàn Tứ Kỳ – Hà Nội đồng thời là đơn vị bảo trợ chuyên môn cho toàn dự án (giới thiệu ngày 19/10).', 1),
('– Đơn vị Bảo trợ Chuyên môn của giải đấu.', '– Đơn vị Bảo trợ Chuyên môn của dự án.', 1),
# Khó khăn triển khai (06/12/2026): Bảng 79 theo mục 4.5
('| Do thay đổi chủ trương tổ chức sự kiện của Nhà trường, nhóm phải bảo vệ đề án qua nhiều vòng và chuyển lịch thi đấu sớm 06 ngày (từ 27–28/11 sang 21– 22/11/2026). |','| Do Nhà trường thay đổi chủ trương tổ chức sự kiện, nhóm chuyển từ bảo vệ đề án với Bộ môn Giáo dục Thể chất (lịch dự kiến 30–31/10) sang bảo vệ với PDP, lịch lùi xuống 28–29/11 theo quy định bảo vệ đề án trước kick-off ít nhất 01 tháng. Lịch này trùng nội dung Lân Sư Rồng tại Đại hội Thể dục Thể thao toàn quốc lần thứ X, nên được đẩy lên 21–22/11/2026 (mục 4.5.2). |',1),
('| Biến động nội bộ khiến đơn vị chuyên môn dự kiến ban đầu không thể tiếp tục đồng hành trực tiếp trong công tác vận hành giải. |','| Biến động nội bộ khiến đơn vị chuyên môn dự kiến ban đầu không thể tiếp tục đồng hành trực tiếp trong công tác vận hành giải (mục 4.5.3). |',1),
('| Một số khách mời đã xác nhận tham dự đến muộn hoặc | Sát giờ khai mạc, một vài đại biểu và khách mời vẫn chưa có mặt đúng khung giờ đón tiếp theo kịch bản. | Liên hệ xác nhận lại lịch trình sát giờ với từng khách mời; linh hoạt điều phối nhịp dẫn của |\n| thay đổi lịch đột xuất. |  | MC và sắp xếp lại vị trí khu vực đại biểu. |','| Một số khách mời đã xác nhận tham dự đến muộn hoặc thay đổi lịch đột xuất. | Sát giờ khai mạc, một vài đại biểu và khách mời vẫn chưa có mặt đúng khung giờ đón tiếp theo kịch bản. | Liên hệ xác nhận lại lịch trình sát giờ với từng khách mời; linh hoạt điều phối nhịp dẫn của MC và sắp xếp lại vị trí khu vực đại biểu. |\n| Giải diễn ra trong tuần thi cuối kỳ của sinh viên. | Ban Tổ chức cần khoảng 80 nhân sự trong hai ngày 21–22/11, trùng lịch thi cuối kỳ của sinh viên Trường Đại học FPT. | Khảo sát lịch rảnh của nhân sự trong hai ngày tổng duyệt và thi đấu, sau đó mới phân công nhiệm vụ cho từng vị trí (mục 4.5.5). |\n| Nghi thức tâm linh của bộ môn trong môi trường học đường. | Bộ môn có tính rủi ro, chấn thương cao nên đi kèm nghi thức cúng bái, trong khi giải tổ chức trong khuôn viên trường. | Được Nhà trường đồng ý tổ chức nghi thức tại phòng thờ tầng 7 tòa Alpha; Ban Tổ chức chuẩn bị đồ thắp hương cho các đoàn (mục 4.5.6). |\n| Nhà trường xem giải là sự kiện độc lập với dự án. | Dự án đã được nhiều người biết đến qua Giai đoạn 1 và 2, nhưng giải cần tên gọi và nhận diện riêng. | Đặt tên "Thiên Linh Tranh Vũ", giữ tông đỏ – vàng, thêm màu nhấn tím, hồng; xin để dự án vẫn được ghi nhận là đơn vị đồng tổ chức trong truyền thông giải (mục 4.5.4). |',1),
    # Khó khăn 4.5.1: bài dự thi Khắc Họa sai chi tiết (06/12/2026)
    ('Do nội dung dự thi đòi hỏi hiểu biết sâu về bộ môn, ngày 20/10/2026 nhóm chuyển hoạt động thành "Tam Linh Kỳ Nguyện" để mọi người có thể tham gia bằng lời chúc gửi các đoàn.',
     'Do nội dung dự thi đòi hỏi hiểu biết sâu về màu sắc, họa tiết của bộ môn, các bài gửi về còn chi tiết chưa đúng, có nguy cơ gây rủi ro truyền thông nếu đăng tải. Ngày 20/10/2026 nhóm chuyển hoạt động thành "Tam Linh Kỳ Nguyện" để mọi người có thể tham gia bằng lời chúc gửi các đoàn; cờ trao các đoàn được tạo từ lời chúc thu thập được thay cho tác phẩm đạt giải Nhất (mục 4.5.1).',1),
    ('Tuy nhiên, cuộc thi chỉ nhận được 15 bài dự thi, không đạt mục tiêu tối thiểu 30 bài: bộ môn có tính đặc thù cao, người tham gia phải tìm hiểu kỹ đặc điểm tạo hình của từng linh vật để không vẽ sai chi tiết. Vì vậy, ngày 20/10 nhóm chuyển hoạt động sang "Tam Linh Kỳ Nguyện" để ai cũng có thể tham gia; mục tiêu tạo ra lá cờ trao cho các đoàn vẫn được giữ nguyên (Hình 16, Hình 17).',
     'Tuy nhiên, cuộc thi chỉ nhận được 15 bài dự thi, không đạt mục tiêu tối thiểu 30 bài. Bộ môn có tính đặc thù cao, người tham gia cần thời gian tìm hiểu màu sắc, họa tiết của từng linh vật, nên các bài gửi về còn có những chi tiết chưa đúng; đăng các bài này lên fanpage để bình chọn có nguy cơ gây rủi ro truyền thông (mục 4.5.1). Vì vậy, ngày 20/10 nhóm chuyển hoạt động sang "Tam Linh Kỳ Nguyện" để ai cũng có thể tham gia. Sản phẩm đầu ra vẫn là lá cờ trao cho các đoàn, nhưng được tạo từ lời chúc thu thập tại booth thay cho tác phẩm đạt giải Nhất (Hình 16, Hình 17).',1),
]
def apply(s):
    for old,new,n in FIXES:
        c=s.count(old)
        assert c==n,(old,c)
        s=s.replace(old,new)
    return s
