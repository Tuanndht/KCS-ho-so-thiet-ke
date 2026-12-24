---
name: kcs-chi-tiet
description: KCS chi tiết bản vẽ một hạng mục kết cấu (mố, trụ, bệ, cọc, dầm, bản mặt cầu, bản dẫn…) theo yêu cầu KCS nội bộ của trưởng nhóm - đối chiếu hình học, cao độ, bố trí cọc; tự bóc tách khối lượng bê tông (cảnh báo từ 2%), cốt thép (cảnh báo từ 5%), kiểm tra thống kê thép và hàm lượng thép; xuất phiếu KCS Word kèm bảng tổng hợp kết quả tính lại. Dùng khi người dùng yêu cầu "KCS chi tiết", "kiểm tra chi tiết bản vẽ mố/trụ/dầm…" của một dự án trong 01-DU AN.
---

# KCS chi tiết bản vẽ hạng mục kết cấu

Yêu cầu KCS nội bộ do trưởng nhóm (Tuannd) đặt ra ngày 22/11/2026, áp dụng cho mọi hạng mục khi được yêu cầu **KCS chi tiết**.
Trình tự chung, mẫu phiếu, cách viết, đặt tên file, sổ theo dõi, sổ lỗi lặp lại: **theo skill `kcs-kiem-tra`** (đọc file đó trước). Skill này chỉ quy định phần riêng của KCS chi tiết.

## Bước 0 - Chuẩn bị
1. Đọc `.claude\skills\kcs-kiem-tra\SKILL.md`, QT, CL-03 mục B0 + mục B của hạng mục (B1 dầm, B2 bản mặt cầu, B3 mố, B4 trụ, B5 cọc, B6 gối/khe/lan can/bản dẫn), Sổ lỗi lặp lại mục B, D. Nếu có bảng tính hạng mục thì thêm CL-02 B0 + mục B tương ứng.
2. Xác định các tờ bản vẽ của hạng mục (bố trí chung hạng mục, bố trí cốt thép, cọc, bảng khối lượng) và các tờ liên quan (bố trí chung cầu, định vị, biện pháp thi công, gối, khe).
3. Bản vẽ PDF chữ dạng nét: xuất ảnh từng tờ (PyMuPDF, `python -I`, zoom 1.7), cắt và phóng to từng hình cần đọc số (zoom 3-4): chính diện, các mặt cắt, mặt bằng, quy cách thép, bảng thống kê.

## Bước 1 - Kiểm tra 6 nội dung (đối chiếu chéo toàn bộ bản vẽ, không kiểm riêng lẻ từng tờ)

1. **Hình học và kích thước:** đối chiếu kích thước giữa mặt đứng, mặt bằng, mặt cắt, hình chiếu cạnh; tính thống nhất về hình dạng, kích thước, vị trí cấu kiện. Cộng chuỗi kích thước thành phần so với kích thước tổng; so với bố trí chung cầu.
2. **Cao độ và bố trí cọc:** cao độ thống nhất giữa các hình (lập chuỗi cao độ khép kín ở tim và ở mép); sơ đồ cọc: số lượng, khoảng cách, vị trí tim cọc, kích thước bệ, khoảng cách mép cọc - mép bệ; đối chiếu với bản vẽ định vị, bố trí chung, biện pháp thi công. Tra TCVN 11823-10 cho khoảng cách cọc và cự ly mép bệ.
3. **Khối lượng bê tông:** bóc tách sơ bộ **từng bộ phận** từ kích thước hình học (ghi rõ kích thước, chiều cao trung bình khi có dốc), so với bảng khối lượng. **Bỏ qua sai lệch < 2%, cảnh báo từ 2% trở lên.** Kiểm cả bê tông lót, ván khuôn, quét nhựa nếu có.
4. **Thống kê cốt thép:** đối chiếu số lượng từng loại thanh giữa hình bố trí, bảng thống kê thép và bảng tổng hợp khối lượng; ký hiệu thanh trên hình phải có trong bảng và ngược lại. Kiểm đường kính, hình dạng, chiều dài thanh so với kích thước cấu kiện (trừ lớp bảo vệ, cộng móc); số thanh = chiều dài bố trí / bước + 1, nhân số cấu kiện.
5. **Khối lượng cốt thép:** tính độc lập từ số lượng x chiều dài x đơn trọng (0.00617 d² kg/m) từng loại thanh, cộng theo nhóm đường kính, so với bảng tổng hợp. **Bỏ qua sai lệch < 5%, cảnh báo từ 5% trở lên.**
6. **Hàm lượng cốt thép:** tính sơ bộ kg/m³ theo từng bộ phận (bệ, thân, tường cánh, tường đỉnh, xà mũ, dầm…); cảnh báo trường hợp bất thường (quá thấp hoặc quá cao so với bộ phận tương tự, hoặc chênh lớn giữa các bộ phận không giải thích được). Kiểm thép co ngót - nhiệt độ tối thiểu (TCVN 11823-5 Đ10.8).

## Nguyên tắc thực hiện
- **Tự tính toán độc lập** từ kích thước và số liệu trên bản vẽ; không mặc định bảng thống kê hoặc bảng khối lượng là đúng.
- **Không tự suy đoán** số liệu không đọc được (chữ chồng, mờ, thiếu kích thước): ghi mức NV để người thiết kế xác minh.
- Chỉ kết luận dựa trên số liệu thực tế đọc được; không sửa bản vẽ.
- Rà mọi tiêu chuẩn ghi trên bản vẽ theo khung dự án (`phaply.py kiem --text`, bảng xử lý trong `kcs-kiem-tra`).
- Căn cứ tiêu chuẩn tra trong thư viện mã hóa (theo `kcs-kiem-tra`), ghi số điều, trang.

## Bước 2 - Xuất phiếu (theo `kcs-kiem-tra` mục B và C3, có các điểm riêng sau)
- **Hình thức đầu ra theo yêu cầu của anh cho từng dự án:** KCS chi tiết riêng, hoặc kèm KCS tổng thể (phiếu riêng hoặc gộp chung). Chưa rõ thì hỏi. Mặc định khi chỉ yêu cầu KCS chi tiết: một phiếu riêng cho hạng mục.
- `HANG_MUC` = "Kết cấu cầu - KCS chi tiết <hạng mục> (bản vẽ)". Phiếu riêng: tên file thêm hậu tố hạng mục `KCS-<Ma DA>-L<n>-<yymmdd>-<HẬU TỐ>.docx` (vd `-MO`, `-TRU`, `-DAM`, `-COC`) và `NGAY_SO` = `yymmdd-<HẬU TỐ>`. Gộp với tổng thể: lỗi chi tiết đưa vào bảng I chung, bảng tổng hợp tính lại để ở bảng II (ghi rõ trong `CHUA_KIEM`).
- `QUY_TAC` ghi thêm: "Yêu cầu KCS nội bộ: bê tông sai lệch ≥ 2%, cốt thép sai lệch ≥ 5% mới cảnh báo."
- **Danh sách lỗi (bảng I):** chỉ các sai lệch, lỗi, nghi vấn; mỗi lỗi ghi vị trí (số trang), số liệu bản vẽ, số liệu tính lại, tỷ lệ sai lệch (ở cột Kiểm tra) và kiến nghị xử lý (cuối nội dung lỗi).
- **Bảng tổng hợp kết quả kiểm tra (bảng II):** khác KCS tổng thể, ghi **đủ các hạng mục đã tính lại, kể cả mục đạt**:
  cột Thông số = hạng mục kiểm; Bản vẽ = số liệu trên bản vẽ (kèm trang); Bảng tính = số liệu em tính lại (ghi cách tính ngắn); Khối lượng = tỷ lệ sai lệch; Kết luận = Đạt / Cảnh báo / Lệch.
  Tối thiểu có các dòng: bê tông từng hạng mục, bê tông lót/ván khuôn (nếu có), thép theo nhóm đường kính, số thanh chính, chiều dài thanh so với hình học, cao độ, bố trí cọc, hàm lượng thép, thép co ngót - nhiệt độ.
- Trong `CHUA_KIEM` ghi: giải thích các cột bảng II; giả thiết khi bóc tách (mặt cắt trung bình, chiều cao trung bình…); phần không bóc tách được và lý do.
- Thêm dòng Sổ theo dõi KCS; đề xuất lỗi lặp lại theo `kcs-kiem-tra` Bước 4 (trừ khi trưởng nhóm nói không cần cho dự án đó).

## Bước 3 - Báo cáo trong chat
Bảng ngắn theo 6 nội dung (kết quả + kết luận), các lỗi chính, phần cần người thiết kế xác minh, đường dẫn phiếu.
