---
name: kcs-ban-ve
description: KCS bản vẽ thiết kế cầu, đường (KCS tổng thể) - giải pháp, cao độ, kích thước chung, số lượng, liên kết, vật liệu, khối lượng tổng thể của cầu; bình đồ, trắc dọc, trắc ngang, áo đường, thoát nước, tổ chức giao thông, đảm bảo giao thông của đường; theo CL-03 / CL-04, Sổ lỗi lặp lại; xuất phiếu KCS Word. Dùng khi anh yêu cầu "KCS bản vẽ", "KCS tổng thể cầu / đường", "kiểm tra bản vẽ" của một dự án trong 01-DU AN.
---

# KCS bản vẽ (tổng thể cầu, đường)

Trình tự chung, nguyên tắc, tra tiêu chuẩn, phân mức, phiếu KCS, sổ theo dõi, đề xuất lỗi lặp lại, xử lý khi anh sửa phiếu:
**theo skill `kcs-kiem-tra`** (đọc file đó trước). Skill này chỉ quy định phần riêng của KCS bản vẽ.
KCS **chi tiết** một hạng mục kết cấu (mố, trụ, cọc, dầm...: bóc khối lượng, thống kê thép) → skill `kcs-chi-tiet`.

## 1. Phạm vi và checklist
| Loại | Nội dung | Checklist |
|---|---|---|
| KCS tổng thể cầu | Giải pháp, cao độ, kích thước chung, số lượng, liên kết, vật liệu, khối lượng tổng thể | CL-03 Phần 0 + A |
| KCS tổng thể đường | Bình đồ, trắc dọc, trắc ngang, áo đường, thoát nước, TCGT, ĐBGT | CL-04 |

Luôn kèm CL-05 (đối chiếu chéo) khi có từ 2 loại tài liệu (bản vẽ + thuyết minh / bảng tính / khối lượng).
Sổ lỗi lặp lại: mục B Bản vẽ, D Khối lượng (và A Thuyết minh nếu đối chiếu thuyết minh).
Có phần đường mà `CLAUDE.md` dự án chưa khai báo tiêu chuẩn đường → hỏi anh rồi ghi vào `CLAUDE.md` dự án.

## 2. Đọc bản vẽ
- PDF chữ dạng nét: xuất ảnh từng trang (PyMuPDF, `python -I`, zoom 1.7), cắt phóng to vùng cần đọc (zoom 3-4). PDF có text: trích text từng trang.
- Ghi chú sửa bằng tay có sẵn trên bản vẽ (đám mây, hộp chữ): lỗi trùng vẫn ghi để theo dõi; nêu trong `CHUA_KIEM`.
- Ghi chú chung, ghi chú bản vẽ: chạy `phaply.py kiem --text "<ghi chú>"` (thư viện Căn cứ pháp lý + Khung tiêu chuẩn) để rà
  mọi tiêu chuẩn theo khung dự án; xử lý kết quả theo bảng "Rà tiêu chuẩn theo khung" của `kcs-kiem-tra`.

## 3. Điểm cần soát (kinh nghiệm đã gặp)
- **Logic chung:** chuỗi cao độ (mặt cầu - lớp phủ - bản - dầm - gối = đỉnh đá kê); đáy dầm so với MNTK; mũi cọc = đáy bệ - L cọc;
  lý trình, bề rộng, dốc ngang thống nhất; trình tự thi công khép kín.
- **Hợp lý:** giải pháp kết cấu, móng, biện pháp thi công, ĐBGT so với điều kiện thực tế; kích thước, khối lượng bất thường.
- *Cầu tổng thể:* lý trình cầu giữa thuyết minh, chính diện, trắc dọc; bề rộng, dốc ngang mố/trụ so với BTC; cao độ mũi cọc,
  L cọc giữa BTC, bản vẽ cọc, BPTC; khối lượng nhân sai số cấu kiện; ghi chú chung khác bản vẽ chi tiết; số liệu sao chép dự án
  khác (đường dẫn file ở lề, cao độ lạ).
- *Đường:* đối chiếu phần tiếp giáp cầu (siêu cao, mở rộng có lấn lên cầu không; dốc ngang cuối cầu); yếu tố đường cong
  (K ≥ L1 + L2, T, P, K tính lại); chiều dài vuốt nối so với đoạn tuyến thực tế; tiêu chí thiết kế (cấp, tốc độ, tải trục, Eyc);
  số làn ghi so với vạch sơn; cọc tiêu, hộ lan; ĐBGT có theo điều kiện thực tế không.
- Tra tiêu chuẩn đường: TCVN 4054:2005, TCVN 13592:2022, TCVN 10380:2014 (đường GTNT), QCVN 07:2023/BXD (phần 4 đường đô thị, cầu, hầm); cầu: TCVN 11823:2017
  (cách tra: `kcs-kiem-tra` mục C2.4).

## 4. Phiếu
- Theo `kcs-kiem-tra` mục C3. `doi_chieu` (bảng II) **chỉ ghi thông số lệch** giữa các tài liệu.
- Phiếu riêng cho đường hoặc trùng ngày: hậu tố `-DUONG`, `-CAU`; gộp cầu + đường theo `kcs-kiem-tra` mục B.
