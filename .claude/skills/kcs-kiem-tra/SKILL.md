---
name: kcs-kiem-tra
description: Quy trình CHUNG của mọi loại KCS hồ sơ thiết kế cầu đường - nguyên tắc, nạp quy tắc QT / checklist / Sổ lỗi lặp lại, tra tiêu chuẩn bằng thư viện số, phân mức A/B/C/NV, xuất phiếu KCS Word A4 ngang, sổ theo dõi, đề xuất lỗi lặp lại chờ duyệt, xử lý khi trưởng nhóm sửa phiếu; chọn skill riêng theo loại hồ sơ (kcs-ban-ve, kcs-bang-tinh, kcs-thuyet-minh, kcs-chi-tiet). Dùng khi người dùng yêu cầu kiểm tra, KCS, soát hồ sơ của một dự án trong 01-DU AN (đọc kèm skill riêng của loại hồ sơ).
---

# KCS hồ sơ thiết kế - quy trình chung

Xưng hô: gọi người dùng là **anh**, xưng **em**. Người KCS mặc định: Tuannd (trưởng nhóm).

## A. Nguyên tắc chung (trưởng nhóm đã thống nhất)
- **Trình tự:** đọc lại quy trình, QT, CL, Sổ lỗi lặp lại → KCS → xuất phiếu → cập nhật sổ theo dõi → lập file đề xuất lỗi lặp lại → chờ duyệt → mới cập nhật sổ lỗi.
- **Checklist và Sổ lỗi lặp lại chỉ là mức tối thiểu.** Phải tự xem tính logic, tính hợp lý và sự phù hợp tiêu chuẩn của toàn bộ hồ sơ.
- **Tự đánh giá và phân mức** A/B/C/NV theo phân tích của mình, kể cả tính hợp lý của giải pháp; nêu đề xuất sửa. Trưởng nhóm quyết định giải pháp. NV chỉ khi thật sự thiếu dữ liệu.
- **Không sửa hồ sơ gốc. Không trích tiêu chuẩn từ trí nhớ.** Không sửa file Word QT, CL (chỉ đề xuất). Không tự suy đoán số liệu không đọc được.
- Mọi đầu ra là **file Word**. File trung gian chỉ ở `$env:TEMP\kcs`, xóa khi xong. File Word đang mở (không đọc/ghi được) thì dừng, nhờ anh đóng file.
- **Quyết định của trưởng nhóm là cuối cùng:** lỗi anh đã xóa khỏi phiếu thì không tự đưa lại; anh nói không cập nhật sổ lỗi (vd công trình nhỏ) thì không lập đề xuất cho dự án đó.

## B. Phạm vi và hình thức đầu ra - theo yêu cầu từng dự án
Anh sẽ yêu cầu riêng cho từng dự án. Làm đúng yêu cầu; **chưa rõ thì hỏi** trước khi làm.
Mỗi loại KCS có **skill riêng** (đọc skill riêng + file này; file này là phần chung):
| Loại | Nội dung | Skill riêng | Checklist |
|---|---|---|---|
| KCS bản vẽ (tổng thể cầu, đường) | Cầu: giải pháp, cao độ, kích thước chung, số lượng, liên kết, vật liệu, khối lượng tổng thể. Đường: bình đồ, trắc dọc, trắc ngang, áo đường, thoát nước, TCGT, ĐBGT | **`kcs-ban-ve`** | CL-03 Phần 0 + A; CL-04 |
| KCS chi tiết `<hạng mục>` | 6 nội dung: hình học, cao độ - cọc, bê tông (2%), thống kê thép, khối lượng thép (5%), hàm lượng thép | **`kcs-chi-tiet`** | CL-03 B0 + B |
| KCS bảng tính | Số liệu đầu vào, tải trọng, tổ hợp, nội lực, kiểm toán theo TCVN 11823; tính lại độc lập | **`kcs-bang-tinh`** | CL-02 |
| KCS thuyết minh | Chính tả, logic, sót dự án khác, pháp lý, tiêu chuẩn, đối chiếu bản vẽ / bảng tính; đánh dấu trên bản sao Word | **`kcs-thuyet-minh`** | (theo skill) |
| Đối chiếu nhanh | Thống nhất số liệu giữa các tài liệu | `kcs-doi-chieu` | CL-05 |
Luôn kèm CL-05 (đối chiếu chéo) khi có từ 2 loại tài liệu. Yêu cầu chung chung "KCS dự án X" mà hồ sơ có nhiều loại → hỏi anh làm loại nào, phiếu chung hay riêng.

**Hình thức phiếu** (theo yêu cầu): mỗi loại một phiếu riêng, hoặc gộp nhiều loại vào một phiếu chung (vd cầu + đường chung, bảng tính riêng). Khi gộp:
- `HANG_MUC` ghi chung (vd "Kết cấu cầu và đường hai đầu cầu - KCS tổng thể"), `LAN_NOP` ghi đủ các file, `QUY_TAC` ghi đủ CL và tiêu chuẩn.
- Số trang ghi rõ file: `(tr.x)` cho file chính, `(file đường tr.x)`, `(file cầu tr.x)` cho file khác; giải thích trong `CHUA_KIEM`.
- Lỗi đã được giải quyết nhờ tài liệu bổ sung thì giữ lại với trạng thái `C`, ghi lý do.
- Xóa phiếu riêng đã gộp; ghi lại Sổ theo dõi cho khớp các phiếu còn lại.

## C. Thực hiện
### C0. Nạp quy tắc (bắt buộc)
`powershell -NoProfile -File ".claude\tools\doc-word.ps1" "00-CHUNG\01-Quy tac"` - đọc kỹ; có `KHONG DOC DUOC` thì dừng.

### C1. Xác định phạm vi
- Dự án, lần nộp (`01-Ho so goc`), loại KCS và hình thức phiếu (mục B). Đọc `CLAUDE.md` dự án; điền các mục còn trống từ hồ sơ (tên dự án, chủ đầu tư, đơn vị thiết kế, bước thiết kế, chủ nhiệm). Có phần đường mà chưa khai báo tiêu chuẩn đường thì hỏi, rồi ghi vào `CLAUDE.md` dự án.
- Liệt kê, phân loại file; PDF chữ dạng nét: xuất ảnh từng trang (PyMuPDF, `python -I`, zoom 1.7), cắt phóng to vùng cần đọc (zoom 3-4). PDF có text: trích text từng trang.
- Đọc CL đã chọn và Sổ lỗi lặp lại (mục A Thuyết minh, B Bản vẽ, C Bảng tính, D Khối lượng; mã A1, B9…); ghi ngày sửa lần cuối của QT, CL.
- File hồ sơ có sẵn ghi chú sửa bằng tay (đám mây, hộp chữ): lỗi trùng vẫn ghi để theo dõi; ghi chú này trong `CHUA_KIEM`.

### C2. Kiểm tra
1. Từng mục checklist và dòng sổ lỗi liên quan.
2. Tự rà toàn bộ:
   - **Logic:** chuỗi cao độ (mặt cầu - lớp phủ - bản - dầm - gối = đỉnh đá kê); đáy dầm so với MNTK; mũi cọc = đáy bệ - L cọc; lý trình, bề rộng, dốc ngang thống nhất; trình tự thi công khép kín.
   - **Hợp lý:** giải pháp kết cấu, móng, biện pháp thi công, ĐBGT so với điều kiện thực tế; kích thước, hàm lượng thép, khối lượng bất thường.
   - **Tiêu chuẩn:** tra điều khoản cụ thể.
3. **Tính lại độc lập** giá trị chính; ngưỡng QT-01 (từ 1% là lỗi) trừ khi anh quy định khác (KCS chi tiết: bê tông 2%, thép 5%).
4. **Tra tiêu chuẩn:** thư viện mã hóa trong repo `TCVN11823` (GitHub Tuanndht/TCVN11823), thư mục `02-Thu vien\01-Tieu chuan thiet ke cau\TCVN 11823-2017\`. Đường dẫn repo: máy nhà `D:\CLAUDE\TCVN11823`, máy cơ quan `C:\Users\Tuannd\Projects\01-CLAUDE\TCVN11823` (máy nào có thư mục thì dùng thư mục đó; `git pull` trước khi tra). Tra bằng `tcvn11823.py` (chạy `python -I tcvn11823.py ...` trong thư mục thư viện):
   - `tim "<từ khóa>"` (không dấu được) → công thức, bảng, điều khoản, toàn văn; `dieu <số> --phan <x>` → toàn văn điều, công thức đã chuẩn hóa chèn sẵn tại vị trí PT; `bang <ID>`; `cong-thuc <ID>`; `cau-tao <phần>` (giới hạn cấu tạo).
   - Trích dẫn ghi "TCVN 11823-x Đy, tr.<in>" - dùng `trich_dan(ID)` / `trich_dan_dieu(số, phần)` (đã là số trang IN).
   - Tính lại độc lập bằng `tc.tinh(ID, ...)`; mục ⚠ (verified=0) trong `DANH_MUC.md` phải kiểm thêm trước khi kết luận lỗi.
   - **TCVN 4054:2005 (đường ô tô)** đã số hóa trong cùng repo, thư mục `02-Thu vien\02-Tieu chuan duong\TCVN 4054-2005\`, công cụ `tcvn4054.py` cùng cách dùng (`tim`, `dieu <số>`, `bang <ID>`, `cong-thuc <ID>`, `gioi-han <chương>`; hướng dẫn `HUONG_DAN.md`). Trích dẫn "TCVN 4054:2005 Đy, tr.<in>" bằng `trich_dan(ID)` / `trich_dan_dieu(số)`; lỗi in của bản 4054 (Bảng 12, 13/14, 21...) xem `TIEN_DO.md`.
   - **TCVN 13592:2022 (đường đô thị)**: thư mục `02-Thu vien\02-Tieu chuan duong\TCVN 13592-2022\`, công cụ `tcvn13592.py` cùng cách dùng. Trích dẫn "TCVN 13592:2022 Đy, tr.<in>", công thức "…, CT (n), tr.<in>". Bản in không có Bảng 32; lỗi in (Bảng 17, 20, 35, 19.5.5...) và so sánh với 4054 xem `TIEN_DO.md`.
   - **TCVN 10380:2014 (đường giao thông nông thôn)**: thư mục `02-Thu vien\02-Tieu chuan duong\TCVN 10380-2014\`, công cụ `tcvn10380.py` cùng cách dùng. Dùng khi hồ sơ có đường cấp A, B, C, D: chọn cấp (Bảng 4), chiều rộng (Bảng 5), bán kính và siêu cao lớn nhất (Bảng 6), mở rộng (Bảng 7), dốc dọc (Bảng 9), cầu (Đ6.3). Trị số trong ngoặc chỉ dùng cho miền núi / địa hình khó khăn / phân kỳ theo chú thích từng bảng. Nguồn Word nên trích dẫn "TCVN 10380:2014 Đy, Bảng n", không ghi trang. Nhiều tiêu chuẩn viện dẫn ở mục 2 đã bị thay thế; lỗi in xem `TIEN_DO.md`.
   - **TCVN 12882:2020 (đánh giá tải trọng khai thác cầu đường bộ)**: thư mục `02-Thu vien\01-Tieu chuan thiet ke cau\TCVN 12882-2020\`, công cụ `tcvn12882.py`. Dùng khi kiểm hồ sơ kiểm định, sửa chữa, tăng cường cầu cũ, xét xe quá tải: hệ số RF (CT 5), hệ số tải trọng IR / OR / hợp pháp / cấp phép (Bảng 7, 11, 12), φc, φs (Bảng 8, 9), tải trọng đặt biển (Đ12.4.2). Trích dẫn "TCVN 12882:2020 Đx, tr.<in>". Lỗi in xem `TIEN_DO.md`.
   - **22TCN 243-98 (quy trình kiểm định cầu trên đường ô tô)**: thư mục `02-Thu vien\01-Tieu chuan thiet ke cau\22TCN 243-98\`, công cụ `tcn243.py`. Dùng khi kiểm đề cương, báo cáo kiểm định, thử tải cầu: nội lực thử tải (Đ3.7, 3.8), hệ số K (4.B.2-4.B.5), chỉ số α (4.B.8), kiểm toán cầu cũ (Phụ lục 3). Trích dẫn "22TCN 243-98 Đx, tr.<in>". Kiểm tra hiệu lực trước khi viện dẫn; lỗi in xem `TIEN_DO.md`.
   - **TCVN 11815:2017 (công trình phụ trợ thi công cầu)**: thư mục `02-Thu vien\01-Tieu chuan thiet ke cau\TCVN 11815-2017\`, công cụ `tcvn11815.py`. Dùng cho vòng vây, đà giáo, trụ tạm, ván khuôn, cầu tạm, lao lắp. Bản in nhiều lỗi công thức: đối chiếu `TIEN_DO.md` trước khi kết luận hồ sơ sai. Hiệu lực chưa tra được: ghi NV.
   - **TCVN 5574:2018 (kết cấu bê tông nhà và công trình)**: thư mục `02-Thu vien\04-Tieu chuan dan dung\TCVN 5574-2018\`, công cụ `tcvn5574.py`. Không dùng cho kết cấu cầu.
   - **QCVN 02:2022/BXD (số liệu điều kiện tự nhiên)**: thư mục `02-Thu vien\05-Tai trong va tac dong\QCVN 02-2022\`.
   - **TCVN 2737:2023 (tải trọng và tác động)**: thư mục `02-Thu vien\05-Tai trong va tac dong\TCVN 2737-2023\`, công cụ `tcvn2737.py`. Dùng cho nhà và công trình không phải cầu đường: tổ hợp (Điều 6), tải sàn (Bảng 4), gió (Điều 10, γf = 2,1), hệ số khí động (Phụ lục F), độ võng và chuyển vị giới hạn (Phụ lục G). Chuyển vị ngang của nhà do gió kiểm theo Bảng G.5; độ võng ngang cột do cầu trục theo Bảng G.3; do nhiệt, lún theo G.2.4.2: hồ sơ lấy lẫn bảng là lỗi. Hồ sơ còn viện dẫn Phụ lục M TCVN 5574:2018 cho độ võng, chuyển vị là lỗi viện dẫn (đã bị Điều 11 và Phụ lục G thay). Bản in có lỗi: xem `TIEN_DO.md`. Cầu đường bộ vẫn theo TCVN 11823.
   - **TCVN 9386-1:2025 (động đất: quy định chung, phổ, nhà)**: thư mục `02-Thu vien\05-Tai trong va tac dong\TCVN 9386-1-2025\`, công cụ `tcvn9386_1.py`. Dùng cho nhà và công trình viện dẫn TCVN 9386: loại phổ theo tỉnh (Phụ lục E), γI theo cấp hậu quả (Bảng 4.3), hệ số ứng xử q (Bảng 5.1, 6.2, 7.2), cấu tạo DCM/DCH. Bản in có lỗi ở (5.5), (5.33), Bảng 7.3: xem `TIEN_DO.md`. Cầu đường bộ vẫn theo TCVN 11823.
   - **TCVN 9386-5:2025 (động đất: nền móng, tường chắn, hóa lỏng)**: thư mục `02-Thu vien\05-Tai trong va tac dong\TCVN 9386-5-2025\`, công cụ `tcvn9386_5.py`. Dùng khi hồ sơ viện dẫn TCVN 9386: đánh giá hóa lỏng (Đ4.1.4, Phụ lục B), kh/kv tường chắn (Đ7.3.2.2), áp lực đất động (Phụ lục E). Cầu đường bộ vẫn theo TCVN 11823. Cùng TCVN 9386-1:2025 thay TCVN 9386:2012: hồ sơ còn ghi bản 2012 là lỗi viện dẫn.
   - **TCVN 13567-1, 2, 3:2022 (thi công, nghiệm thu bê tông nhựa nóng; thay TCVN 8819:2011)**: thư mục `02-Thu vien\02-Tieu chuan duong\TCVN 13567-2022\`, công cụ `tcvn13567.py`. Luôn ghi phần: 1 = BTNC nhựa thường, 2 = BTNC polyme, 3 = bán rỗng, phụ lục A..G của phần 1 = 101..107 (`dieu("8.4.4.1", phan=1)`). Phần 2, 3 chỉ in điều khác phần 1. Trích dẫn "TCVN 13567-1:2022 Đy, tr.<in>". Dùng kiểm chiều dầy và phạm vi áp dụng lớp BTN (Bảng 1), tưới thấm bám / dính bám (8.4.4), chỉ tiêu hỗn hợp (Bảng 3), nghiệm thu (9.6). Hồ sơ còn viện dẫn TCVN 8819:2011 → nêu lỗi viện dẫn. Phần 4 đến 8 chưa có trong thư viện → ghi `CHƯA TRA`. Lỗi in xem `TIEN_DO.md`.
   - **QCVN 07:2023/BXD (hạ tầng kỹ thuật - BẮT BUỘC)**: thư mục `02-Thu vien\02-Tieu chuan duong\QCVN 07-2023\`, công cụ `qcvn07.py`. 10 phần đánh số riêng → luôn ghi phần: `dieu("2.9.5", phan=4)`, trích dẫn "QCVN 07-4:2023/BXD Đy, tr.<in>". Đường đô thị, cầu, hầm trong đô thị: QCVN 07-4 (bảng + 83 giới hạn lời văn `gioi_han(4)`); chiếu sáng 07-7; thoát nước 07-2, tuy nen 07-3 mới có ứng viên tự động `gioi_han_tu_dong(phan, tu_khoa)` (verified=0, đọc điều gốc trước khi kết luận). Vi phạm quy chuẩn → xét mức A.
   - **QCVN 41:2024/BGTVT (báo hiệu đường bộ - BẮT BUỘC)**: thư mục `02-Thu vien\00-Quy chuan\QCVN 41-2024\`, công cụ `qcvn41.py`. Phần = số Điều (`dieu("18.2")`); phụ lục = 100 + thứ tự chữ cái (A=101, B=102, C=103, D=104, E=105, F=106, G=107, I=109, K=111, M=113, P=116 → `dieu("B.17", phan=102)`). Nguồn là bản Word: số trang là trang PDF chuyển từ Word, **trích dẫn ghi "QCVN 41:2024/BGTVT Điều 18 khoản 18.2" / "Phụ lục G mục G1.3"**, không ghi trang. Dùng cho bản vẽ tổ chức giao thông, ATGT, biển báo, vạch sơn, cọc tiêu, tiêu phản quang, hộ lan, cột km, mốc lộ giới: hệ số và kích thước biển (`P12-B1-tra`), vị trí / độ cao biển (`gioi_han(16)`, `(17)`, `(18)`), điều kiện đặt biển (`P102-B.17` tĩnh không P.117, `P103-C.1` chỗ ngoặt, `P103-C.19` dốc), vạch kẻ đường (`gioi_han(107)`, Bảng G.1, CT (1), (2)), cọc tiêu (`P55-55.7`). Mô-đun z Phụ lục M (`P113-BZ-tra`) là verified=0; lỗi in, mâu thuẫn nội bộ (Bảng 5 và P.24, R.412/R.413/R.421...) xem `TIEN_DO.md`. Vi phạm quy chuẩn → xét mức A.
   - **Rà tiêu chuẩn theo khung - BẮT BUỘC với mọi loại KCS** (bản vẽ, chi tiết, bảng tính, thuyết minh, đối chiếu; anh chỉ đạo 24/12/2026: lấy khung tiêu chuẩn dự án làm chuẩn). Lấy hết tiêu chuẩn hồ sơ viện dẫn (thuyết minh, ghi chú bản vẽ, đầu bảng tính), chạy `phaply.py kiem`, đưa kết quả vào phiếu:

     | Kết quả | Xử lý |
     |---|---|
     | `OK` | đúng khung |
     | `BI_THAY_THE` | lỗi viện dẫn tiêu chuẩn cũ; đề xuất tên và mã hiện hành, chép đúng theo khung. KCS thuyết minh: gạch ngang dòng cũ, thêm dòng mới ngay bên dưới |
     | Lặp lại (tự đếm, `kiem` không báo) | văn bản, tiêu chuẩn liệt kê từ 2 lần trong danh mục. KCS thuyết minh: gạch ngang các lần sau (quy tắc ở `kcs-thuyet-minh` mục 2.4) |
     | `NGHI_VAN` (chữ đỏ trong khung) | tra hiệu lực bằng `kiem-hieu-luc.py`; chưa chắc thì ghi mức NV |
     | `KHAC_NAM` | lỗi sai năm so với khung |
     | `NGOAI_KHUNG` | nêu để thiết kế giải trình hoặc anh bổ sung khung; không mặc nhiên là sai |

     Đọc cả tên tiêu chuẩn: tên và mã trong hồ sơ phải khớp dòng của khung. Có dòng `⚠ NGUỒN` (file Word của khung mới hơn dữ liệu) thì chạy `_xay_dung.py --cap-nhat` trước. Mã trong khung mà VSQI báo hết hiệu lực: báo riêng cho anh để cập nhật khung, không ghi là lỗi của hồ sơ. Không tự sửa khung.
   - **Căn cứ pháp lý + Khung tiêu chuẩn của dự án** (bảng của anh, số hóa 06/12/2026): thư mục `02-Thu vien\00-Phap ly\02-Khung tieu chuan\`, công cụ `phaply.py`. Mỗi lần KCS chạy `python -I phaply.py kiem "<thuyết minh .docx/.pdf>"` (hoặc `kiem --text "..."` với ghi chú bản vẽ): `BI_THAY_THE` = viện dẫn văn bản pháp lý đã bị thay thế (nêu văn bản mới **trích y nguyên** dòng "→ nguyên văn" / `thay-the "<số hiệu cũ>"` - chuỗi gốc trong bảng anh đã cấp, không tự viết lại; anh chỉ đạo 06/12/2026), `KHONG_CO_TRONG_BANG` = chưa có trong bảng (không kết luận hiệu lực từ trí nhớ). Mục ⚠ (`can_kiem`, ghi chú soát) đối chiếu văn bản gốc trước khi ghi lỗi. Trích dẫn "theo Tham chiếu pháp lý dòng PL-xx-nn" / "Khung tiêu chuẩn dòng KT-xnnn". Hướng dẫn `HUONG_DAN.md`, vấn đề của bảng gốc `TIEN_DO.md`.
   - **Luật / Nghị định / Thông tư về xây dựng** (toàn văn, số hóa 08/12/2026: Luật XD 135/2025/QH15, NĐ 165/2024, 206/2026, 207/2026, 217/2026, 275/2025, TT 34/2026/TT-BXD): thư mục `02-Thu vien\00-Phap ly\01-Luat nghi dinh\`, công cụ `vbpl.py` (`dieu ND207 32 5 a`, `tim "..."`, `trich ...` cho chuỗi trích dẫn). Kiểm **cấp công trình** ghi trong hồ sơ bằng hàm TT 34 (`tinh cap_cau_duong_bo nhip_max=.. chieu_cao_tru=..`, `cap_ham`, `cap_tuong_chan`, `cap_duong_oto`...; cấp = cấp cao nhất các tiêu chí), rồi các hệ quả: bảo hành (`thoi_han_bao_hanh`, `muc_tien_bao_hanh` - NĐ 207 Điều 32), công trình ảnh hưởng lớn ATCĐ (`anh_huong_lon_an_toan` - NĐ 217 PL IV), đất bảo vệ / hành lang an toàn cầu đường (`dat_bao_ve_cau`, `hanh_lang_cau`, `hanh_lang_duong` - NĐ 165 Điều 10, 11). Bảng TT 34 1.1/1.2/1.3/1.5 và `gh-tu-dong` là verified=0: đối chiếu văn bản gốc trước khi ghi lỗi. Hiệu lực văn bản chỉ theo chữ văn bản / bảng Tham chiếu pháp lý, không theo trí nhớ. Hướng dẫn `HUONG_DAN.md`.
   - **Hiệu lực tiêu chuẩn (TCVN, QCVN):** `python -X utf8 ".claude\tools\kiem-hieu-luc.py" "TCVN 8819:2011" ...` tra trang VSQI, cho tình trạng và tiêu chuẩn thay thế. Hồ sơ viện dẫn tiêu chuẩn hết hiệu lực → nêu lỗi, ghi nguồn VSQI và ngày tra. `Không có trên VSQI` (TCCS, sai số hiệu...) không có nghĩa là hết hiệu lực. Báo cáo định kỳ cả khung tiêu chuẩn: `05-CLAUDE\00-Phap ly\03-Hieu luc tieu chuan\`.
   - Tài liệu chưa có trong thư viện mà cần dùng thường xuyên → đề xuất số hóa bằng skill `doc-tieu-chuan`.
   - Chỉ mở PDF khi cần hình vẽ/đồ thị (`tc.hinh(phan)` cho số trang). Tiêu chuẩn chưa có trong thư viện → ghi `CHƯA TRA`, nêu trong `CHUA_KIEM`.
5. **Phân mức:** A an toàn, chịu lực, cao độ khống chế, vi phạm tiêu chuẩn; B sai, lệch số liệu, khối lượng; C hình thức; NV thiếu dữ liệu.
6. Lần nộp L2+: đọc phiếu cũ và `03-Phan hoi`, đưa lỗi cũ vào phiếu mới với trạng thái O/C.

**Điểm cần soát theo loại hồ sơ (kinh nghiệm đã gặp):** nằm trong skill riêng - bản vẽ cầu / đường: `kcs-ban-ve` mục 3;
bảng tính (dầm, khe, gối...): `kcs-bang-tinh` mục 3; thuyết minh: `kcs-thuyet-minh`; chi tiết hạng mục: `kcs-chi-tiet`.

### C3. Xuất phiếu (Word, A4 ngang)
Mẫu `00-CHUNG\03-Mau\Phieu KCS.docx`: thông tin (Dự án, Mã DA, Chủ đầu tư, Đơn vị thiết kế, Hạng mục, Bước TK, Lần nộp, Ngày kiểm, Người KCS - **không có ô Người lập**); tổng hợp số lỗi; bảng lỗi `STT | Nội dung lỗi | Kiểm tra | Mức độ | Trạng thái`; bảng II đối chiếu; phạm vi kiểm tra; ô ký Người KCS, Chủ nhiệm thiết kế.

1. JSON UTF-8 `$env:TEMP\kcs\phieu.json`:
   ```json
   { "info": { "MA_DA":"", "DU_AN":"", "CHU_DAU_TU":"", "DON_VI_TK":"", "HANG_MUC":"", "BUOC_TK":"",
               "LAN":"1", "LAN_NOP":"L1 - <tên file>", "NGAY_KIEM":"dd/mm/yyyy", "NGAY_SO":"yymmdd[-HẬUTỐ]",
               "NGUOI_KCS":"Tuannd", "QUY_TAC":"QT-01, CL-.. - sửa dd/mm/yyyy. Tiêu chuẩn: ...", "CHUA_KIEM":"1. ...\n2. ..." },
     "loi": [ { "noi_dung":"", "kiem_tra":"", "muc":"A|B|C|NV", "trang_thai":"O|C" } ],
     "doi_chieu": [ { "thong_so":"", "thuyet_minh":"", "ban_ve":"", "bang_tinh":"", "khoi_luong":"", "ket_luan":"" } ] }
   ```
2. **Cách viết** - ngắn gọn nhưng đủ ý, người thiết kế đọc hiểu ngay:
   - `noi_dung`: câu nêu lỗi + `cụ thể:` các giá trị mâu thuẫn, **số trang ngay sau từng ý**; cuối câu đề nghị sửa nếu cần. Vd: `Lý trình cầu không thống nhất, cụ thể: thuyết minh Km0+97.32 (tr.10); trắc dọc Km0+22.64 (tr.8). Đề nghị sửa theo trắc dọc.`
   - `kiem_tra`: chỉ phép tính lại, điều khoản đã tra, hoặc `CHƯA TRA`; không ghi chung chung (để trống).
   - `doi_chieu`: KCS tổng thể **chỉ ghi thông số lệch**; KCS chi tiết ghi đủ kết quả tính lại (xem `kcs-chi-tiet`).
   - Ghi đơn vị, cấp bê tông theo MPa (không dùng mác M300…).
3. Tạo phiếu: `tao-phieu-kcs.ps1 -Data <json> -Out "01-DU AN\<du an>\02-Ket qua KCS\KCS-<Ma DA>-L<n>-<yymmdd>[-HẬUTỐ].docx"`.
   Tên file không có mã hạng mục, ngày `yymmdd`; phiếu riêng hoặc trùng ngày thì thêm hậu tố (`-BT` bảng tính, `-DUONG`, `-MO`, `-TRU`, `-DAM`…) **và** `NGAY_SO` = `yymmdd-HẬUTỐ`. Công cụ báo `CANH BAO - con o giu cho chua dien` thì bổ sung JSON.
4. **Sổ theo dõi KCS** (`02-Ket qua KCS\So theo doi KCS.docx`): thêm dòng `[["auto","dd/mm/yyyy","L<n>","<Hạng mục>","<file phiếu>","A / B / C / NV","Tuannd",""]]` bằng `them-dong-word.ps1`. Khi gộp/sửa phiếu làm số dòng hoặc số lỗi thay đổi: ghi lại toàn bộ bảng bằng `ghi-lai-so-loi.ps1 -File "<sổ theo dõi>" -Data <json các dòng, cột # ghi số>`.

5. **Phiếu cuối để người lập sửa hồ sơ** (anh chỉ đạo 01/01/2027, cầu CADA): khi anh yêu cầu gộp, gom mọi phiếu của lần kiểm thành **một phiếu**, hậu tố `-TH`:
   - Mỗi lỗi một ý ngắn: `<file> tr.x: sai gì`. Các lỗi cùng chỗ, cùng cách sửa thì gộp. Cột Kiểm tra chỉ ghi căn cứ và ảnh hưởng (giá trị của hồ sơ để trong ngoặc).
   - Cách sửa nằm ở cột **"Chốt đề nghị chỉnh sửa"** ngay sau cột Kiểm tra, không lặp trong Nội dung lỗi. Ghi giá trị mới cụ thể (vd `Av = 157 mm²`), không ghi "xem lại".
   - Trong JSON thêm trường `"chot"` cho từng lỗi; tạo phiếu xong chạy `python -X utf8 .claude\tools\them-cot-chot.py "<phieu.json>" "<phieu.docx>"`.
   - Các đề nghị trong cùng phiếu không được mâu thuẫn nhau (một đại lượng chỉ có một giá trị sửa).

### C4. Đề xuất lỗi lặp lại (chờ duyệt)
1. So lỗi trong phiếu với sổ; lỗi có tính chung viết một câu (đối tượng + sai thế nào), không tên dự án; xếp mục A/B/C/D.
2. Markdown → `md-sang-word.ps1` ra `00-CHUNG\04-Loi lap lai\Cho duyet\<Ma DA> - De xuat loi lap lai - <yymmdd>[-HẬUTỐ].docx`, bảng `# | Mô tả lỗi | Đề xuất | Duyệt` (Đề xuất: `Thêm mới vào mục X` / `Gộp vào <mã>` / `Trùng <mã>, không thêm`).
3. Báo anh, chờ duyệt. Anh nói không cần (vd công trình nhỏ) thì bỏ qua bước này cho dự án đó.

**Khi anh duyệt hoặc yêu cầu cập nhật trực tiếp:** chỉ lấy dòng được đồng ý; thêm mới ở cuối mục với mã kế tiếp, không đánh số lại mã cũ; gộp thì sửa câu mã cũ cho bao quát. Đọc sổ, lập lại toàn bộ danh sách JSON `[["A","THUYẾT MINH"],["A1","..."],…]`, chạy `ghi-lai-so-loi.ps1 -Data <json>` (mặc định ghi vào sổ lỗi chung). Lưu bản ghi (cột Duyệt, mã trong sổ) vào `Da duyet\`; anh không duyệt thì ghi "Không" và cũng chuyển vào `Da duyet\`.

### C5. Khi trưởng nhóm sửa phiếu
- Đọc lại phiếu anh đã sửa (file phải đóng). Giữ đúng lỗi anh giữ, **không đưa lại lỗi anh đã xóa**, giữ ý anh sửa (vd "Đề nghị sửa bản vẽ thành D18").
- Biên tập cho thống nhất: bổ sung số trang, giá trị cụ thể cho câu anh rút gọn; cột Kiểm tra theo cách anh làm (anh để trống thì để trống); bảng II chỉ giữ dòng liên quan lỗi còn lại; cập nhật `CHUA_KIEM` (số lỗi viện dẫn), số lượng theo mức.
- Tạo lại phiếu từ JSON (cùng tên file), cập nhật Sổ theo dõi; nếu anh yêu cầu thì cập nhật sổ lỗi (mục C4).

- **Cột "Chốt đề nghị chỉnh sửa" do anh sửa là quyết định cuối.** Luôn đọc lại phiếu trên đĩa trước khi làm bước sau:

  | Anh ghi | Hiểu là |
  |---|---|
  | "Bỏ qua", "Không cần sửa", "Để như cũ", "đã đúng" (kể cả ghi sau đề nghị cũ, vd `...=> bỏ qua`) | Không yêu cầu sửa, không ghi chú lên PDF, không đưa vào sổ lỗi |
  | "Kiểm tra", "Ghi chú kiểm tra" | Ghi chú dạng **Kiểm tra**, nêu hai giá trị đang lệch, không khẳng định sai |
  | "Chỉnh sửa", "Sửa", "Đề nghị sửa" | Giữ đề nghị sửa đã nêu, kèm giá trị mới |
  | Câu anh viết mới | Dùng đúng ý anh, thay đề nghị cũ |

- Phiếu đang mở trong Word (có file `~$...`): không ghi đè; lưu tên mới hoặc báo anh các chỗ cần sửa.
- Em nêu sai thì nói rõ và rút lỗi, không lặng lẽ bỏ.

### C6. Ghi chú lên PDF cho người sửa (khi anh yêu cầu)
Dùng `.claude\tools\ghi-chu-pdf.py` (cách dùng và mẫu JSON ở đầu file). Quy định:
- Chỉ ghi lên **bản sao** `02-Ket qua KCS\<tên gốc> - KCS ghi chu.pdf`. File đã có thì kiểm anh đã sửa chưa trước khi ghi đè. Không thêm, bớt trang để số trang vẫn khớp phiếu.
- Chỉ ghi các mục anh giữ lại ở cột chốt. Mỗi ghi chú: `Mục n (mức)` + cách sửa + giá trị mới, 1-3 câu.
- Khoanh **đúng ô số cần sửa**, ở mọi trang có số đó và các trang dùng lại kết quả (bảng RF); lời ghi ở lề phải. Chạy `--dong` để lấy tọa độ.
- Xuất ảnh mọi trang có ghi chú để xem lại: khung đúng số, không đè dòng bên cạnh, đường nối không gạch ngang số.
- Báo anh: số ghi chú từng file, mục nào không ghi và lý do.

### C7. Báo cáo trong chat
Ngắn gọn: số lỗi theo mức, 3-5 lỗi quan trọng, phần chưa kiểm, đường dẫn phiếu và file đề xuất; nêu rõ chỗ em đã làm khác thông thường hoặc cần anh quyết định.
