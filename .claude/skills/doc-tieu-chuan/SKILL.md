---
name: doc-tieu-chuan
description: Số hóa (đọc và ghi nhớ) tiêu chuẩn, quy chuẩn, tài liệu kỹ thuật PDF thành thư viện số tra cứu được (toàn văn markdown theo điều, bảng chuẩn hóa, công thức và giới hạn định lượng thành hàm Python có kiểm thử, JSON, SQLite, SQL, công cụ tra và trích dẫn số trang in). Dùng khi người dùng yêu cầu "số hóa", "đọc và ghi nhớ", "mã hóa" một tiêu chuẩn / quy chuẩn / tài liệu (TCVN, QCVN, 22TCN, AASHTO...) hoặc sửa / dựng lại thư viện trong repo TCVN11823.
---

# doc-tieu-chuan (bản trỏ từ thư mục KCS)

Skill đầy đủ và công cụ nằm trong repo thư viện (đồng bộ GitHub):
- máy nhà: `D:\CLAUDE\TCVN11823\.claude\skills\doc-tieu-chuan\`
- máy cơ quan: `C:\Users\Tuannd\Projects\01-CLAUDE\TCVN11823\.claude\skills\doc-tieu-chuan\`

**Yêu cầu cố định của anh (06/12/2026), áp dụng cho MỌI lần số hóa:** đọc hết tài liệu theo đường dẫn anh đưa (đường dẫn trống / sai thì hỏi lại), ghi nhớ nội dung thành đủ 4 dạng file **.md, .py, .json, .sql**, và làm thêm các yêu cầu bổ sung anh ghi trong mục "YÊU CẦU CỐ ĐỊNH" của SKILL.md trong repo. Yêu cầu riêng của từng lần thì anh sẽ nói rõ, làm thêm vào danh sách này.

**Việc đầu tiên:** `git pull --ff-only` trong repo, rồi **đọc `SKILL.md` trong thư mục trên và làm theo đúng quy trình** (khám PDF → đọc hết toàn văn → chuẩn hóa bảng / công thức / giới hạn có kiểm thử tính tay → `cau_hinh.py` → dựng bằng `scripts\xay_dung_chung.py` → kiểm độ phủ điều khoản → tài liệu → nối vào `kcs-kiem-tra` → commit + push).

Tóm tắt nguyên tắc (chi tiết trong SKILL.md của repo):
- Không trích từ trí nhớ; bảng phức tạp phải xem ảnh trang; `verified=1` chỉ khi đã đối chiếu.
- Không tự sửa trị số bản in: cài như bản in + ghi lỗi in vào `TIEN_DO.md`; diễn giải → `verified=0`.
- Trích dẫn bằng số trang IN; mỗi hàm ≥ 2 kiểm thử tính tay, đạt 100 %.
- Thư viện đặt ở `<repo>\02-Thu vien\<nhóm>\<MA-NAM>\` (nhóm cùng tên thư mục gốc trong `01-Tieu chuan`: `00-Quy chuan`, `01-Tieu chuan thiet ke cau`, `02-Tieu chuan duong`), công cụ tra là bản sao `scripts\tra_cuu.py` đặt tên theo mã (vd `qcvn07.py`).
- File trung gian (raw.txt, ảnh trang) để trong scratchpad, không để trong thư mục KCS.
- Nguồn là file Word (.docx): chuyển bản sao sang PDF bằng Word vào `<thư viện>\_nguon\` (bị .gitignore bỏ qua) rồi dựng; mẫu `00-Quy chuan\QCVN 41-2024` (`_xay_dung.py`).
