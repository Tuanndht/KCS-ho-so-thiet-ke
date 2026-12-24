---
name: kcs-bang-tinh
description: KCS bảng tính kết cấu cầu, đường (dầm, bản mặt cầu, mố, trụ, móng cọc, khe, gối, tường chắn, áo đường...) - số liệu đầu vào, tải trọng, tổ hợp, nội lực, kiểm toán theo TCVN 11823 và tiêu chuẩn liên quan; tính lại độc lập các giá trị chính; đối chiếu số liệu bảng tính với bản vẽ; theo CL-02 và Sổ lỗi lặp lại; xuất phiếu KCS Word. Dùng khi anh yêu cầu "KCS bảng tính", "kiểm tra bảng tính" của một dự án trong 01-DU AN.
---

# KCS bảng tính

Trình tự chung, nguyên tắc, tra tiêu chuẩn, phân mức, phiếu KCS, sổ theo dõi, đề xuất lỗi lặp lại, xử lý khi anh sửa phiếu:
**theo skill `kcs-kiem-tra`** (đọc file đó trước). Skill này chỉ quy định phần riêng của KCS bảng tính.

## 1. Phạm vi và checklist
- Số liệu đầu vào, tải trọng, tổ hợp, nội lực, kiểm toán theo TCVN 11823 (hoặc tiêu chuẩn dự án khai báo): **CL-02**
  (B0 chung + mục B của hạng mục có bảng tính).
- Kèm CL-05 khi có bản vẽ / thuyết minh để đối chiếu. Sổ lỗi lặp lại: mục C Bảng tính (và B Bản vẽ khi đối chiếu số liệu).
- Bảng tính Excel: đọc cả công thức (không chỉ giá trị), ô ẩn, sheet ẩn, tên miền; file .xls cũ / có Name lỗi xử lý như
  khi đọc file mẫu (openpyxl, vá Print_Titles `#N/A`).

## 2. Cách kiểm
1. **Đầu vào so với bản vẽ:** kích thước mặt cắt, cấp bê tông (MPa), cốt thép, cáp DƯL, vật liệu, cao độ, khẩu độ, tọa độ mặt cắt
   kiểm tra khớp bản vẽ và thuyết minh.
2. **Tải trọng và tổ hợp:** đủ tải trọng; hệ số tải trọng, hệ số điều chỉnh η, tổ hợp theo TCVN 11823-3 (tra Bảng 3, 4 bằng thư viện số).
3. **Tính lại độc lập** các giá trị chính (nội lực khống chế, sức kháng, ứng suất, hệ số an toàn) bằng `tc.tinh(ID, ...)` của
   thư viện số hoặc tính tay; ngưỡng QT-01 (từ 1 % là lỗi) trừ khi anh quy định khác. Ghi phép tính lại vào cột `kiem_tra`.
4. **Kết luận bảng tính so với kết quả:** kết luận "đạt" có đúng với số liệu; kết quả có được đưa vào bản vẽ / thuyết minh.
5. **Thiếu bảng tính:** phần dưới, bản mặt cầu, lan can, khe, gối... tùy phạm vi hồ sơ.

## 3. Điểm cần soát (kinh nghiệm đã gặp)
- *Bảng tính dầm:* hệ số phân bố dầm biên phải lấy max(đòn bẩy x hệ số làn, công thức); số tao mất dính bám (≤ 25 % tổng,
  ≤ 40 % mỗi hàng - TCVN 11823-5 Đ11.4.3); Ec, Eci theo TCVN 11823-5 Đ4.2.4; khs co ngót = 2.00 - 0.014H, khc từ biến = 1.56 - 0.008H;
  fr (0.63√f'c, 0.52√f'c chỉ cho Đ8.3.4.3); tọa độ mặt cắt kiểm tra khớp số liệu; cốt thép, cáp, vật liệu nhập trong bảng tính
  so với bản vẽ; bảng tính khe, gối (công thức, cấu tạo, chuyển vị thống nhất); thiếu bảng tính phần dưới, bản mặt cầu, lan can.
- Rà mọi tiêu chuẩn bảng tính viện dẫn theo khung dự án (`phaply.py kiem --text`, bảng xử lý trong `kcs-kiem-tra`).
- Mọi trị số tiêu chuẩn dẫn trong bảng tính phải tra lại bằng thư viện số (không trích từ trí nhớ); mục ⚠ verified=0 kiểm thêm.

## 4. Phiếu
- Theo `kcs-kiem-tra` mục C3; phiếu riêng hậu tố `-BT` (và `NGAY_SO` = `yymmdd-BT`).
- Bảng II `doi_chieu`: thông số lệch giữa bảng tính và bản vẽ / thuyết minh; nếu anh yêu cầu, thêm kết quả tính lại các giá trị chính.
