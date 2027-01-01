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
   kiểm tra khớp bản vẽ và thuyết minh. Có bản vẽ thì **xem bản vẽ trước khi ghi lỗi kích thước, thể tích, cốt thép**: CADA
   từng nêu sai thể tích xà mũ vì không biết phần vút hẹp hơn phần trên (2,00 và 1,30 m).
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
- *Bảng tính đánh giá tải trọng (RF, TCVN 12882)* - rút từ cầu CADA, 01/01/2027:
  - Tĩnh tải: so từng dòng của bảng RF với bảng nội lực (dầm ngang lấy nhầm số mối nối dọc; mối nối dọc cộng trùng ở MDC3);
    dầm ngang, bản bê tông mặt cầu phải cùng trị số và cùng loại DC / DW ở bảng tính dầm, mố, trụ.
  - Gờ lan can: dầm biên tính đủ, dầm trong chia đều cho các dầm (anh chốt).
  - Lực cắt: RF phải tính cả ở mặt cắt ngay sau đoạn thu sườn, Ls/8, Ls/4, 3Ls/8, Ls/2, không chỉ tại gối. Cốt đai từng mặt cắt đọc theo
    lưới thép trên bản vẽ. fpo = 0,7fpu. φ chỉ nhân một lần. Hệ số phân bố dầm trong nhiều làn dùng S/3600: TCVN 11823-4 Bảng 11 in nhầm
    S/7600, dấu hiệu là kết quả 2 làn nhỏ hơn 1 làn.
  - Số bó cáp tính mất mát (N, F) bằng số bó thực. Dầm biên có be và diện tích mối nối dọc riêng.
  - Nội lực hoạt tải ở phần kiểm toán và phần RF phải là một bộ; sức kháng tính ra và sức kháng đưa vào RF phải bằng nhau.
  - Mố, trụ: lực hãm các xe cùng cánh tay đòn, cùng số làn; mô men tại đáy bệ cộng chiều cao bệ; thép dựng biểu đồ P-M đúng số thanh và
    vị trí; xà mũ dùng bề rộng phần dưới; nén uốn có lưu ý độ mảnh, thân trụ xem như dầm hẫng.
  - TTGH sử dụng III chỉ có RF cấp IR (Đ12.5.3).
- Rà mọi tiêu chuẩn bảng tính viện dẫn theo khung dự án (`phaply.py kiem --text`, bảng xử lý trong `kcs-kiem-tra`).
- Mọi trị số tiêu chuẩn dẫn trong bảng tính phải tra lại bằng thư viện số (không trích từ trí nhớ); mục ⚠ verified=0 kiểm thêm.

## 4. Quy ước anh đã chốt
**Áp dụng chung** (anh chỉ đạo 01/01/2027), không nêu thành lỗi:
- Tính sức kháng cắt dầm **không cần trừ ống ghen** trong bề rộng sườn bv. TCVN 11823-5 Đ8.2.9 có quy định trừ; nếu RF hoặc tỷ số cắt
  sát 1,0 thì báo riêng anh trong chat kèm con số.
- **Số điều ghi kiểu 22TCN 272-05** (5.4.2.4, 5.7.3.3.2...) cạnh công thức: không yêu cầu sửa. Vẫn nêu khi ghi *tên* tiêu chuẩn đã hết hiệu lực
  hoặc khi công thức, trị số sai.

**Riêng cầu CADA** (kiểm định cầu cũ), anh chốt không yêu cầu sửa. Đây là tiền lệ, chưa phải quy tắc chung: gặp lại ở dự án khác thì vẫn
kiểm và hỏi anh, không tự bỏ qua:
- γEH = 1,00 khi đánh giá mố; mất mát ứng suất theo công thức 22TCN 272-05; tọa độ, góc uốn, lực căng cáp lệch nhỏ so với bản vẽ.
- Mô men nứt không kể dự ứng lực; cốt đai tường thân mố; RF xe [3] dùng P-M của HL93; ghép V, Mx, My lớn nhất của các trường hợp.
- Chưa có bảng tổng hợp RF; φc = 1,00 chưa kèm báo cáo kiểm định.
- φs = 1,00 cho cầu 4 dầm cách nhau 2,10 m anh xác nhận đúng (TCVN 12882 Bảng 9: 0,95 chỉ khi cự ly dầm ≤ 1,22 m; chú thích 0,85 cho cầu hẹp không dự trữ không áp dụng ở CADA).

## 5. Phiếu
- Theo `kcs-kiem-tra` mục C3; phiếu riêng hậu tố `-BT` (và `NGAY_SO` = `yymmdd-BT`).
- Bảng II `doi_chieu`: thông số lệch giữa bảng tính và bản vẽ / thuyết minh; nếu anh yêu cầu, thêm kết quả tính lại các giá trị chính.
