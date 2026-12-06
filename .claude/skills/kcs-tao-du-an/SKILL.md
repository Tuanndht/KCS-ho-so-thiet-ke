---
name: kcs-tao-du-an
description: Tạo thư mục KCS cho một dự án mới từ khung mẫu _MAU DU AN. Dùng khi người dùng muốn bắt đầu KCS dự án mới. Tham số là mã và tên dự án.
---

# Tạo thư mục dự án KCS

1. Lấy mã dự án và tên dự án từ tham số. Nếu thiếu thì hỏi người dùng.
   Tên thư mục: `<MA DA>-<Ten du an khong dau>` (bỏ dấu, thay ký tự đặc biệt bằng khoảng trắng).
2. Kiểm tra `01-DU AN\<ten thu muc>` chưa tồn tại. Nếu đã có thì dừng và báo cho người dùng.
3. Sao chép toàn bộ `01-DU AN\_MAU DU AN` sang thư mục mới, gồm các file Word mẫu (`So theo doi KCS.docx`, `DOC TRUOC.docx`). Không sửa thư mục mẫu.
4. Điền mã và tên dự án vào `CLAUDE.md` của dự án mới. Hỏi người dùng các mục còn lại (bước thiết kế,
   tiêu chuẩn đường, chủ trì, người KCS…). Mục nào người dùng chưa biết thì để trống.
5. Báo lại đường dẫn thư mục mới và nhắc người dùng chép hồ sơ vào `01-Ho so goc\L1-<yyyymmdd>`.
