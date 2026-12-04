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
]
def apply(s):
    for old,new,n in FIXES:
        c=s.count(old)
        assert c==n,(old,c)
        s=s.replace(old,new)
    return s
