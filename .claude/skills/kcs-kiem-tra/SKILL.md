---
name: kcs-kiem-tra
description: KCS hồ sơ thiết kế cầu đường (bản vẽ cầu, đường, bảng tính, khối lượng) theo quy tắc, checklist Word và Sổ lỗi lặp lại; phạm vi và hình thức đầu ra (KCS tổng thể, chi tiết, hoặc cả hai; phiếu chung hay riêng) theo yêu cầu của trưởng nhóm cho từng dự án; xuất phiếu KCS Word A4 ngang, cập nhật sổ theo dõi, đề xuất lỗi lặp lại chờ duyệt; xử lý khi trưởng nhóm sửa phiếu. Dùng khi người dùng yêu cầu kiểm tra, KCS, soát hồ sơ của một dự án trong 01-DU AN.
---

# KCS hồ sơ thiết kế

Xưng hô: gọi người dùng là **anh**, xưng **em**. Người KCS mặc định: Tuannd (trưởng nhóm).

## A. Nguyên tắc chung (trưởng nhóm đã thống nhất)
- **Trình tự:** đọc lại quy trình, QT, CL, Sổ lỗi lặp lại → KCS → xuất phiếu → cập nhật sổ theo dõi → lập file đề xuất lỗi lặp lại → chờ duyệt → mới cập nhật sổ lỗi.
- **Checklist và Sổ lỗi lặp lại chỉ là mức tối thiểu.** Phải tự xem tính logic, tính hợp lý và sự phù hợp tiêu chuẩn của toàn bộ hồ sơ.
- **Tự đánh giá và phân mức** A/B/C/NV theo phân tích của mình, kể cả tính hợp lý của giải pháp; nêu đề xuất sửa. Trưởng nhóm quyết định giải pháp. NV chỉ khi thật sự thiếu dữ liệu.
- **Không sửa hồ sơ gốc. Không trích tiêu chuẩn từ trí nhớ.** Không sửa file Word QT, CL (chỉ đề xuất). Không tự suy đoán số liệu không đọc được.
- Mọi đầu ra là **file Word**. File trung gian chỉ ở `$env:TEMP\kcs`, xóa khi xong. File Word đang mở (không đọc/ghi được) thì dừng, nhờ anh đóng file.
- **Quyết định của trưởng nhóm là cuối cùng:** lỗi anh đã xóa khỏi phiếu thì không tự đưa lại; anh nói không cập nhật sổ lỗi (vd công trình nhỏ) thì không lập đề xuất cho dự án đó.

## B. Phạm vi và hình thức đầu ra - theo yêu cầu từng dự án
Anh sẽ yêu cầu riêng cho từng dự án. Làm đúng yêu cầu; **chưa rõ thì hỏi** trước khi làm:
| Loại | Nội dung | Skill / checklist |
|---|---|---|
| KCS tổng thể cầu | Giải pháp, cao độ, kích thước chung, số lượng, liên kết, vật liệu, khối lượng tổng thể | CL-03 Phần 0 + A; mục C này |
| KCS tổng thể đường | Bình đồ, trắc dọc, trắc ngang, áo đường, thoát nước, TCGT, ĐBGT | CL-04; mục C này |
| KCS bảng tính | Số liệu đầu vào, tải trọng, tổ hợp, nội lực, kiểm toán theo TCVN 11823 | CL-02; mục C này |
| KCS chi tiết `<hạng mục>` | 6 nội dung: hình học, cao độ - cọc, bê tông (2%), thống kê thép, khối lượng thép (5%), hàm lượng thép | **skill `kcs-chi-tiet`** |
Luôn kèm CL-05 (đối chiếu chéo) khi có từ 2 loại tài liệu.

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
   - **QCVN 07:2023/BXD (hạ tầng kỹ thuật - BẮT BUỘC)**: thư mục `02-Thu vien\02-Tieu chuan duong\QCVN 07-2023\`, công cụ `qcvn07.py`. 10 phần đánh số riêng → luôn ghi phần: `dieu("2.9.5", phan=4)`, trích dẫn "QCVN 07-4:2023/BXD Đy, tr.<in>". Đường đô thị, cầu, hầm trong đô thị: QCVN 07-4 (bảng + 83 giới hạn lời văn `gioi_han(4)`); chiếu sáng 07-7; thoát nước 07-2, tuy nen 07-3 mới có ứng viên tự động `gioi_han_tu_dong(phan, tu_khoa)` (verified=0, đọc điều gốc trước khi kết luận). Vi phạm quy chuẩn → xét mức A.
   - **Căn cứ pháp lý + Khung tiêu chuẩn của dự án** (bảng của anh, số hóa 06/12/2026): thư mục `02-Thu vien\00-Phap ly\02-Khung tieu chuan\`, công cụ `phaply.py`. Mỗi lần KCS chạy `python -I phaply.py kiem "<thuyết minh .docx/.pdf>"` (hoặc `kiem --text "..."` với ghi chú bản vẽ): `BI_THAY_THE` = viện dẫn văn bản pháp lý đã bị thay thế (nêu văn bản mới), `KHAC_NAM` / `NGOAI_KHUNG` = tiêu chuẩn khác năm hoặc ngoài khung dự án, `KHONG_CO_TRONG_BANG` = chưa có trong bảng (không kết luận hiệu lực từ trí nhớ). Mục ⚠ (`can_kiem`, ghi chú soát) đối chiếu văn bản gốc trước khi ghi lỗi. Trích dẫn "theo Tham chiếu pháp lý dòng PL-xx-nn" / "Khung tiêu chuẩn dòng KT-xnnn". Hướng dẫn `HUONG_DAN.md`, vấn đề của bảng gốc `TIEN_DO.md`.
   - Tài liệu chưa có trong thư viện mà cần dùng thường xuyên → đề xuất số hóa bằng skill `doc-tieu-chuan`.
   - Chỉ mở PDF khi cần hình vẽ/đồ thị (`tc.hinh(phan)` cho số trang). Tiêu chuẩn chưa có trong thư viện → ghi `CHƯA TRA`, nêu trong `CHUA_KIEM`.
5. **Phân mức:** A an toàn, chịu lực, cao độ khống chế, vi phạm tiêu chuẩn; B sai, lệch số liệu, khối lượng; C hình thức; NV thiếu dữ liệu.
6. Lần nộp L2+: đọc phiếu cũ và `03-Phan hoi`, đưa lỗi cũ vào phiếu mới với trạng thái O/C.

**Điểm cần soát theo loại hồ sơ (kinh nghiệm đã gặp):**
- *Cầu tổng thể:* lý trình cầu giữa thuyết minh, chính diện, trắc dọc; bề rộng, dốc ngang mố/trụ so với BTC; cao độ mũi cọc, L cọc giữa BTC, bản vẽ cọc, BPTC; khối lượng nhân sai số cấu kiện; ghi chú chung khác bản vẽ chi tiết; số liệu sao chép dự án khác (đường dẫn file ở lề, cao độ lạ).
- *Đường:* đối chiếu phần tiếp giáp cầu (siêu cao, mở rộng có lấn lên cầu không; dốc ngang cuối cầu); yếu tố đường cong (K ≥ L1 + L2, T, P, K tính lại); chiều dài vuốt nối so với đoạn tuyến thực tế; tiêu chí thiết kế (cấp, tốc độ, tải trục, Eyc); số làn ghi so với vạch sơn; cọc tiêu, hộ lan; ĐBGT có theo điều kiện thực tế không.
- *Bảng tính dầm:* hệ số phân bố dầm biên phải lấy max(đòn bẩy x hệ số làn, công thức); số tao mất dính bám (≤ 25% tổng, ≤ 40% mỗi hàng - TCVN 11823-5 Đ11.4.3); Ec, Eci theo TCVN 11823-5 Đ4.2.4; khs co ngót = 2.00 - 0.014H, khc từ biến = 1.56 - 0.008H; fr (0.63√f'c, 0.52√f'c chỉ cho Đ8.3.4.3); tọa độ mặt cắt kiểm tra khớp số liệu; cốt thép, cáp, vật liệu nhập trong bảng tính so với bản vẽ; bảng tính khe, gối (công thức, cấu tạo, chuyển vị thống nhất); thiếu bảng tính phần dưới, bản mặt cầu, lan can.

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

### C4. Đề xuất lỗi lặp lại (chờ duyệt)
1. So lỗi trong phiếu với sổ; lỗi có tính chung viết một câu (đối tượng + sai thế nào), không tên dự án; xếp mục A/B/C/D.
2. Markdown → `md-sang-word.ps1` ra `00-CHUNG\04-Loi lap lai\Cho duyet\<Ma DA> - De xuat loi lap lai - <yymmdd>[-HẬUTỐ].docx`, bảng `# | Mô tả lỗi | Đề xuất | Duyệt` (Đề xuất: `Thêm mới vào mục X` / `Gộp vào <mã>` / `Trùng <mã>, không thêm`).
3. Báo anh, chờ duyệt. Anh nói không cần (vd công trình nhỏ) thì bỏ qua bước này cho dự án đó.

**Khi anh duyệt hoặc yêu cầu cập nhật trực tiếp:** chỉ lấy dòng được đồng ý; thêm mới ở cuối mục với mã kế tiếp, không đánh số lại mã cũ; gộp thì sửa câu mã cũ cho bao quát. Đọc sổ, lập lại toàn bộ danh sách JSON `[["A","THUYẾT MINH"],["A1","..."],…]`, chạy `ghi-lai-so-loi.ps1 -Data <json>` (mặc định ghi vào sổ lỗi chung). Lưu bản ghi (cột Duyệt, mã trong sổ) vào `Da duyet\`; anh không duyệt thì ghi "Không" và cũng chuyển vào `Da duyet\`.

### C5. Khi trưởng nhóm sửa phiếu
- Đọc lại phiếu anh đã sửa (file phải đóng). Giữ đúng lỗi anh giữ, **không đưa lại lỗi anh đã xóa**, giữ ý anh sửa (vd "Đề nghị sửa bản vẽ thành D18").
- Biên tập cho thống nhất: bổ sung số trang, giá trị cụ thể cho câu anh rút gọn; cột Kiểm tra theo cách anh làm (anh để trống thì để trống); bảng II chỉ giữ dòng liên quan lỗi còn lại; cập nhật `CHUA_KIEM` (số lỗi viện dẫn), số lượng theo mức.
- Tạo lại phiếu từ JSON (cùng tên file), cập nhật Sổ theo dõi; nếu anh yêu cầu thì cập nhật sổ lỗi (mục C4).

### C6. Báo cáo trong chat
Ngắn gọn: số lỗi theo mức, 3-5 lỗi quan trọng, phần chưa kiểm, đường dẫn phiếu và file đề xuất; nêu rõ chỗ em đã làm khác thông thường hoặc cần anh quyết định.
