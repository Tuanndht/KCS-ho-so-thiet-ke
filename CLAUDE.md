# KCS HỒ SƠ THIẾT KẾ CẦU ĐƯỜNG - HƯỚNG DẪN CHO CLAUDE

## Trình tự bắt buộc mỗi lần KCS

1. **Trước khi KCS:** đọc lại quy trình chung `.claude\skills\kcs-kiem-tra\SKILL.md` **và** skill riêng của loại hồ sơ: bản vẽ (tổng thể cầu, đường) `kcs-ban-ve`, chi tiết hạng mục `kcs-chi-tiet`, bảng tính `kcs-bang-tinh`, thuyết minh `kcs-thuyet-minh` (thư mục `.claude\skills\<tên>\SKILL.md`), quy tắc QT, checklist CL áp dụng và Sổ lỗi lặp lại. Luôn đọc lại, không dùng nội dung nhớ từ lần trước. Phạm vi (tổng thể, chi tiết, bảng tính, đường) và hình thức phiếu (riêng hay gộp) theo yêu cầu của trưởng nhóm cho từng dự án; chưa rõ thì hỏi.
2. **Khi KCS:** checklist và Sổ lỗi lặp lại chỉ là các lỗi cơ bản hay gặp, là mức tối thiểu. Ngoài ra phải tự xem xét:
   - **Tính logic:** số liệu, cao độ, kích thước, trình tự thi công khép kín và nhất quán giữa các tài liệu.
   - **Tính hợp lý:** giải pháp kết cấu, sơ đồ nhịp, móng, biện pháp thi công có phù hợp điều kiện địa hình, địa chất, thủy văn, thi công không; kích thước, hàm lượng thép, khối lượng có bất thường không.
   - **Sự phù hợp với tiêu chuẩn:** tra điều khoản cụ thể (thư viện tiêu chuẩn đã mã hóa), ghi số điều và trang.
   - **Rà tiêu chuẩn theo khung (bắt buộc, mọi loại KCS; anh chỉ đạo 24/12/2026):** Khung tiêu chuẩn của dự án (`05-CLAUDE\00-Phap ly\02-Khung tieu chuan\Khung tieu chuan cua du an.doc`) là chuẩn. Mọi tiêu chuẩn, quy chuẩn hồ sơ viện dẫn đều phải đối chiếu với khung, theo mục "Rà tiêu chuẩn theo khung" của skill `kcs-kiem-tra`.
   Claude tự đánh giá và phân mức (A/B/C/NV) theo phân tích của mình, kể cả vấn đề về tính hợp lý của giải pháp. Mỗi vấn đề ghi rõ lý do và **đề xuất giải pháp cụ thể** ở cuối nội dung lỗi (phiếu không còn cột Đề nghị sửa; riêng phiếu cuối gửi người lập sửa có cột "Chốt đề nghị chỉnh sửa", xem `kcs-kiem-tra` mục C3.5). Trưởng nhóm quyết định giải pháp cuối cùng (trưởng nhóm chỉ đạo ngày 22/11/2026, thay cho cách hiểu hẹp của QT-01 mục 6). Chỉ ghi NV khi thật sự thiếu dữ liệu để kết luận.
3. **Sau khi KCS:** thống kê lỗi có tính lặp lại vào file đề xuất `00-CHUNG\04-Loi lap lai\Cho duyet\<Ma DA> - De xuat loi lap lai - <yymmdd>.docx` và báo trưởng nhóm.
4. **Chỉ khi trưởng nhóm duyệt xong** mới cập nhật vào Sổ lỗi lặp lại, rồi chuyển file đề xuất sang `Da duyet`. Không ghi thẳng vào sổ khi chưa duyệt.

## Quy tắc gốc nằm trong file Word (do trưởng nhóm biên soạn)

Toàn bộ quy tắc và checklist KCS là **các file Word trong `00-CHUNG`**. File này chỉ hướng dẫn cách đọc các file đó.

- `00-CHUNG\01-Quy tac\*.docx`: quy tắc KCS (QT-01…), **bắt buộc đọc trước mọi lần KCS**
- `00-CHUNG\02-Checklist\*.docx`: checklist theo hạng mục (CL-01…), đọc những file áp dụng cho hạng mục đang kiểm
- `00-CHUNG\04-Loi lap lai\So loi lap lai.docx`: lỗi hay gặp ở các dự án trước, đọc mỗi lần KCS và kiểm thêm các dòng liên quan đến hạng mục đang kiểm

**Cách đọc:** không mở trực tiếp file .docx. Chạy công cụ đọc:

```
powershell -NoProfile -File ".claude\tools\doc-word.ps1" "00-CHUNG\01-Quy tac"
powershell -NoProfile -File ".claude\tools\doc-word.ps1" "00-CHUNG\02-Checklist\CL-02 Ket cau cau.docx"
```

Các quy định:
- **Luôn đọc lại** file Word ở đầu mỗi phiên KCS, không dùng nội dung nhớ từ lần trước, vì trưởng nhóm có thể đã sửa.
- Ghi vào đầu phiếu KCS ngày sửa lần cuối của từng file quy tắc và checklist đã dùng (công cụ có in ra ngày này).
- Nếu file Word không đọc được (đang mở hoặc bị khóa) thì dừng lại và báo người dùng, **không KCS khi thiếu quy tắc**.
- Khi các file mâu thuẫn nhau: `CLAUDE.md` của dự án (quy định riêng) được ưu tiên trước QT-xx, QT-xx được ưu tiên trước CL-xx.
- Claude **không sửa** các file Word quy tắc và checklist. Chỉ đề xuất nội dung để trưởng nhóm tự sửa.
- Dù quy tắc Word ghi gì, luôn giữ nguyên tắc: **không sửa hồ sơ gốc** và **không trích tiêu chuẩn từ trí nhớ**.

## Mọi file đầu ra cho người dùng phải là Word (.docx)

- **Phiếu KCS:** dùng `tao-phieu-kcs.ps1` để tạo từ mẫu `00-CHUNG\03-Mau\Phieu KCS.docx`.
- **Sổ theo dõi KCS của dự án** (`02-Ket qua KCS\So theo doi KCS.docx`) và **Sổ lỗi lặp lại** (`00-CHUNG\04-Loi lap lai\So loi lap lai.docx`): thêm dòng bằng `them-dong-word.ps1`.
- **Báo cáo hoặc văn bản khác** mà người dùng yêu cầu (tổng hợp, giải trình…): viết nội dung dạng Markdown vào thư mục tạm, rồi chuyển sang Word bằng `md-sang-word.ps1`.
- File trung gian (JSON, Markdown, script) **chỉ đặt trong thư mục tạm** (`$env:TEMP\kcs`), xóa sau khi tạo xong file Word. Không để lại trong `01-DU AN` hay `00-CHUNG`.
- Không tạo .md, .txt, .xlsx hay .pdf trong thư mục dự án, trừ khi người dùng yêu cầu.
- Nếu không ghi được file Word vì file đang mở, báo người dùng đóng file rồi chạy lại.

## Git (anh chỉ đạo 06/12/2026)

- Thư mục này là repo git **chỉ chứa skill, công cụ và CLAUDE.md** (`.gitignore` dạng danh sách cho phép: `.claude/skills/`, `.claude/tools/`, `CLAUDE.md`).
- Tạo hoặc sửa skill / công cụ → **bắt buộc** commit file đó và push ngay, không cần hỏi.
- **Không** đưa lên git phiếu KCS, hồ sơ dự án, quy tắc / checklist / sổ (`00-CHUNG`, `01-DU AN`): các thư mục này đồng bộ bằng OneDrive.

## Cấu trúc thư mục

```
02-KCS ho so thiet ke/
├── CLAUDE.md                ← file này
├── HUONG DAN SU DUNG.docx   ← hướng dẫn cho thành viên nhóm
├── 00-CHUNG/
│   ├── 01-Quy tac/          ← QT-xx .docx (trưởng nhóm sửa)
│   ├── 02-Checklist/        ← CL-xx .docx (trưởng nhóm sửa)
│   ├── 03-Mau/              ← Phieu KCS.docx (Word A4 ngang, ô giữ chỗ {{...}})
│   └── 04-Loi lap lai/      ← So loi lap lai.docx (sổ chung, chỉ cập nhật sau khi trưởng nhóm duyệt)
│       ├── Cho duyet/       ← file đề xuất lỗi lặp lại của từng dự án, chờ duyệt
│       └── Da duyet/        ← file đề xuất đã cập nhật vào sổ
├── 01-DU AN/
│   ├── _MAU DU AN/          ← khung mẫu, KHÔNG sửa
│   └── <Ma DA>-<Ten DA>/    ← mỗi dự án một thư mục, có CLAUDE.md riêng
└── .claude/
    ├── skills/              ← lệnh /kcs-...
    └── tools/
        ├── doc-word.ps1     ← đọc file Word (quy tắc, checklist, phiếu cũ)
        ├── tao-phieu-kcs.ps1 ← đổ dữ liệu JSON vào mẫu phiếu Word
        ├── them-cot-chot.py  ← thêm cột "Chốt đề nghị chỉnh sửa" vào phiếu KCS
        ├── ghi-chu-pdf.py    ← ghi chú KCS lên bản sao PDF (khung đỏ, lời ghi ở lề, mục lục)
        ├── them-dong-word.ps1 ← thêm dòng vào bảng cuối của file Word (các sổ)
        ├── md-sang-word.ps1  ← chuyển văn bản Markdown sang Word (báo cáo khác)
        ├── ghi-lai-so-loi.ps1 ← ghi lại toàn bộ Sổ lỗi lặp lại (chèn, sửa dòng giữa các mục)
        ├── kiem-hieu-luc.py  ← tra hiệu lực tiêu chuẩn trên trang VSQI (tra từng mã, hoặc cả khung và xuất báo cáo Word)
        └── cai-skill-nguoi-dung.ps1 ← cài bản trỏ của skill lên cấp người dùng, để gọi được từ mọi thư mục
```

Tiêu chuẩn gốc nằm ở `OneDrive\05-CLAUDE\01-Tieu chuan\` (máy nhà `E:\OneDrive\...`, máy cơ quan `C:\Users\Tuannd\OneDrive\...`).
**Tra tiêu chuẩn từ thư viện số, không mở PDF gốc:** TCVN 11823:2017 đã số hóa đầy đủ trong repo `TCVN11823\02-Thu vien\01-Tieu chuan thiet ke cau\TCVN 11823-2017\` (công cụ `tcvn11823.py`, danh mục `DANH_MUC.md`, Excel `TCVN_11823_2017.xlsx`); TCVN 12882:2020 (đánh giá tải trọng khai thác cầu) trong `TCVN11823\02-Thu vien\01-Tieu chuan thiet ke cau\TCVN 12882-2020\` (công cụ `tcvn12882.py`); 22TCN 243-98 (quy trình kiểm định cầu) trong `TCVN11823\02-Thu vien\01-Tieu chuan thiet ke cau\22TCN 243-98\` (công cụ `tcn243.py`); TCVN 11815:2017 (công trình phụ trợ thi công cầu) trong `TCVN11823\02-Thu vien\01-Tieu chuan thiet ke cau\TCVN 11815-2017\` (công cụ `tcvn11815.py`); TCVN 5574:2018 (kết cấu bê tông nhà, công trình) trong `TCVN11823\02-Thu vien\04-Tieu chuan dan dung\TCVN 5574-2018\` (công cụ `tcvn5574.py`); QCVN 02:2022/BXD (số liệu điều kiện tự nhiên) trong `TCVN11823\02-Thu vien\05-Tai trong va tac dong\QCVN 02-2022\`; TCVN 2737:2023 (tải trọng và tác động, độ võng và chuyển vị giới hạn cho nhà) trong `TCVN11823\02-Thu vien\05-Tai trong va tac dong\TCVN 2737-2023\` (công cụ `tcvn2737.py`); TCVN 9386-1:2025 (động đất: phổ phản ứng, quy định cho nhà) trong `TCVN11823\02-Thu vien\05-Tai trong va tac dong\TCVN 9386-1-2025\` (công cụ `tcvn9386_1.py`); TCVN 9386-5:2025 (động đất: nền móng, tường chắn, hóa lỏng) trong `TCVN11823\02-Thu vien\05-Tai trong va tac dong\TCVN 9386-5-2025\` (công cụ `tcvn9386_5.py`); TCVN 4054:2005 (đường ô tô) trong `TCVN11823\02-Thu vien\02-Tieu chuan duong\TCVN 4054-2005\` (công cụ `tcvn4054.py`); TCVN 13592:2022 (đường đô thị) trong `TCVN11823\02-Thu vien\02-Tieu chuan duong\TCVN 13592-2022\` (công cụ `tcvn13592.py`); TCVN 10380:2014 (đường giao thông nông thôn) trong `TCVN11823\02-Thu vien\02-Tieu chuan duong\TCVN 10380-2014\` (công cụ `tcvn10380.py`); TCVN 13567-1, 2, 3:2022 (thi công, nghiệm thu bê tông nhựa nóng) trong `TCVN11823\02-Thu vien\02-Tieu chuan duong\TCVN 13567-2022\` (công cụ `tcvn13567.py`); QCVN 07:2023/BXD (hạ tầng kỹ thuật, bắt buộc) trong `TCVN11823\02-Thu vien\02-Tieu chuan duong\QCVN 07-2023\` (công cụ `qcvn07.py`); QCVN 41:2024/BGTVT (báo hiệu đường bộ, bắt buộc) trong `TCVN11823\02-Thu vien\00-Quy chuan\QCVN 41-2024\` (công cụ `qcvn41.py`); **căn cứ pháp lý + khung tiêu chuẩn của dự án** (bảng Word của anh trong `OneDrive\05-CLAUDE\00-Phap ly\02-Khung tieu chuan`) trong `TCVN11823\02-Thu vien\00-Phap ly\02-Khung tieu chuan\` (công cụ `phaply.py`, lệnh `kiem` rà văn bản pháp lý đã bị thay thế và tiêu chuẩn ngoài khung trong hồ sơ); **toàn văn Luật / Nghị định / Thông tư về xây dựng** (Luật XD 135/2025, NĐ 165/2024, 206, 207, 217/2026, 275/2025, TT 34/2026/TT-BXD cấp công trình; nguồn `OneDrive\05-CLAUDE\00-Phap ly\01-Luat- nghi dinh`) trong `TCVN11823\02-Thu vien\00-Phap ly\01-Luat nghi dinh\` (công cụ `vbpl.py`: tra Điều/khoản/điểm, tìm toàn văn, hàm cấp công trình, bảo hành, hành lang an toàn). Số hóa thêm tài liệu: skill `doc-tieu-chuan` - cách tra xem `kcs-kiem-tra` bước C2.4.
Thêm file QT hoặc CL mới chỉ cần đặt vào đúng thư mục, đặt tên theo dạng `QT-xx …` hoặc `CL-xx …`. Claude tự nhận.
