# Ghi chú: dùng chung kho từ tài khoản Claude thứ hai

Ghi lại từ cuộc trò chuyện trên claude.ai ngày 03/12/2026, để các phiên Claude Code đọc được.

## Bối cảnh
- Trang có hai tài khoản Claude, cả hai đều gói Pro.
- Gói Pro không chia sẻ được Project giữa hai tài khoản. Chỉ gói Team/Enterprise mới chia sẻ được, và chỉ trong cùng tổ chức.
- Cách dùng chung: kho GitHub này (`tamlinhvukhuc-ui/-N`, tên gốc "ĐỒ ÁN"). Kho nằm trên GitHub chứ không thuộc tài khoản Claude nào, nên tài khoản nào kết nối GitHub và có quyền vào kho thì đều làm việc được.

## Hiện trạng kho (03/12/2026)
- Mới có 1 commit khởi tạo: `README.md`, `CLAUDE.md`, `.gitignore`, `docs/` và `src/` còn trống.
- Nội dung làm ở các phiên bên tài khoản thứ nhất **chưa được push**. Cần mở lại các phiên đó và yêu cầu Claude "commit và push toàn bộ nội dung đã làm lên GitHub", nếu không thì có thể mất khi máy đám mây tạm thời bị thu hồi.
- Kho đang để **public**. Nên chuyển sang private nếu đồ án có nội dung riêng tư.

## Quy ước làm việc từ hai tài khoản
- Luôn `git pull` trước khi làm và push ngay sau khi xong (xem `CLAUDE.md`).
- Nếu hai bên làm cùng lúc thì dùng branch riêng và merge qua pull request để tránh ghi đè lên nhau.
- Lịch sử chat không đi theo kho. Thông tin nào cần cho phiên sau thì ghi vào `docs/`.
