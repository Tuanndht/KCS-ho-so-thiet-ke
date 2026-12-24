---
name: kcs-doi-chieu
description: Đối chiếu chéo số liệu giữa thuyết minh, bản vẽ, bảng tính và bảng khối lượng của một dự án theo checklist đối chiếu (CL-05, file Word). Dùng khi người dùng muốn kiểm tra nhanh tính thống nhất của hồ sơ.
---

# Đối chiếu chéo hồ sơ

1. Nạp quy tắc và checklist (bắt buộc, mỗi lần chạy):
   ```
   powershell -NoProfile -File ".claude\tools\doc-word.ps1" "00-CHUNG\01-Quy tac"
   powershell -NoProfile -File ".claude\tools\doc-word.ps1" "00-CHUNG\02-Checklist\CL-05 Doi chieu.docx"
   ```
   Nếu tên file CL đã đổi thì liệt kê `00-CHUNG\02-Checklist\` để tìm file đối chiếu.
2. Xác định dự án và lần nộp, đọc `CLAUDE.md` của dự án.
3. Với mỗi thông số trong CL có áp dụng cho dự án, tìm giá trị trong từng loại tài liệu và ghi lại nguồn (file, trang, ô, bản vẽ).
4. Ghi từng thông số vào mảng `doi_chieu` của JSON (mục II của phiếu Word), trong đó:
   - Khớp: ✓
   - Lệch: ghi `Lệch - <mức>`, đồng thời thêm một dòng vào mảng `loi` theo mức độ quy định trong QT/CL
   - Không tìm thấy: ghi "—"
   Danh mục tiêu chuẩn của các tài liệu cũng phải thống nhất với nhau và với khung dự án (`phaply.py kiem`, bảng xử lý trong `kcs-kiem-tra`).
5. Xuất phiếu Word theo Bước 3 của skill `kcs-kiem-tra`, với `HANG_MUC` = "Đối chiếu chéo" và `HANG_MUC_MA` = `DC`.
6. Báo cáo ngắn trong chat: số thông số đã đối chiếu, số chỗ lệch và các chỗ lệch quan trọng.
