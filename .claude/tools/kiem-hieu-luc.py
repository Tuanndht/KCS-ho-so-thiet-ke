# -*- coding: utf-8 -*-
"""Kiểm tra định kỳ hiệu lực tiêu chuẩn, quy chuẩn trên Cổng thông tin của Viện TCCL Việt Nam (VSQI).

Nguồn danh sách: khung tiêu chuẩn của dự án (thư viện số, data/khung.json) + BO_SUNG dưới đây.
Kết quả: báo cáo Word trong 05-CLAUDE/00-Phap ly/03-Hieu luc tieu chuan/, kèm du-lieu/ket-qua.json để so với lần trước.
Tên báo cáo có "CO THAY DOI" khi có tiêu chuẩn đổi tình trạng so với lần trước.

Chạy tay:   python -X utf8 kiem-hieu-luc.py            (cả danh sách, khoảng 30 phút, lâu hơn nếu trang chặn)
            python -X utf8 kiem-hieu-luc.py "TCVN 8819:2011" "QCVN 41:2024/BGTVT"   (tra nhanh, chỉ in ra màn hình)
Chỉ gửi số hiệu tiêu chuẩn lên trang VSQI, không gửi thông tin dự án.
Trang VSQI chặn (503) khi hỏi dồn dập: hỏi lần lượt từng mã, cách nhau NGHI giây; gặp 503 thì chờ rồi hỏi tiếp.
Kết quả lưu dần; chạy lại trong vòng 7 ngày thì chỉ hỏi các mã chưa có kết quả. Mã chưa tra được ghi riêng,
KHÔNG coi là "không có" hay "hết hiệu lực", và vẫn so với kết quả xác định gần nhất.
"""
import datetime, html, json, os, re, sys, time, urllib.error, urllib.parse, urllib.request
from pathlib import Path

GOC = Path(__file__).resolve().parents[3]                       # .../05-CLAUDE
RA = GOC / "00-Phap ly" / "03-Hieu luc tieu chuan"
REPO = [Path(p) for p in (os.environ.get("TCVN11823_REPO", ""), r"C:\Users\Tuannd\Projects\01-CLAUDE\TCVN11823", r"D:\CLAUDE\TCVN11823") if p]
WEB = "https://tieuchuan.vsqi.gov.vn"
NGHI, CHO_503, SO_LAN_CHO, HAN_NGAY = 3, 600, 12, 7      # giây; giây; lần; ngày dùng lại kết quả


class BiChan(Exception):
    """Trang trả 503/429 hoặc không kết nối được."""


# Tiêu chuẩn đang dùng hoặc đã số hóa nhưng không có trong khung (thêm mã mới vào đây)
BO_SUNG = ["TCVN 9437:2012", "TCVN 9398:2012", "TCVN 8478:2010", "TCVN 12882:2020", "TCVN 13594-5:2023", "TCVN 5664:2009",
           "TCVN 13567-1:2022", "TCVN 13567-2:2022", "TCVN 13567-3:2022", "TCVN 9386-1:2025", "TCVN 5574:2018", "TCVN 2737:2023",
           "TCVN 10304:2025", "TCVN 10380:2014", "TCVN 11815:2017", "QCVN 07-4:2023/BXD"]
# Tiêu chuẩn nhiều phần: trang VSQI chỉ có mã từng phần
PHAN = {"TCVN 11823:2017": [1, 2, 3, 4, 5, 6, 9, 10, 11, 12, 13, 14]}

# Dòng khung ghi gộp một dải, khung.json chỉ có hai mã đầu và cuối: mã đầu -> các mã ở giữa
DAI = {"TCVN 3105÷3120:2022": [f"TCVN {i}:2022" for i in range(3105, 3121) if i not in (3108, 3110)],
       "TCVN 7493:2005": [f"TCVN {i}:2005" for i in range(7494, 7504)]}


def danh_sach():
    ma = {}
    for r in REPO:
        f = r / "02-Thu vien" / "00-Phap ly" / "02-Khung tieu chuan" / "data" / "khung.json"
        if f.exists():
            for d in json.loads(f.read_text(encoding="utf-8")):
                for m in d["ma"]:
                    ma.setdefault(m, []).append(d["id"])
            break
    else:
        raise SystemExit("Khong tim thay khung.json trong repo TCVN11823")
    for m in BO_SUNG:
        ma.setdefault(m, ["bổ sung"])
    for m, ps in PHAN.items():
        if m in ma:
            n = ma.pop(m); so, nam = m.split(":")
            for p in ps:
                ma.setdefault(f"{so}-{p}:{nam}", n)
    for m, ds in DAI.items():
        for x in ds if m in ma else []:
            ma.setdefault(x, ma[m])
    ma.pop("TCVN 3105÷3120:2022", None)
    for m in [x for x in ma if "÷" in x]:                   # "TCVN 8817-1÷15:2011" -> từng phần
        g = re.fullmatch(r"(.+)-\(?(\d+)÷(\d+)\)?:(\d{4})", m)
        if g:
            n = ma.pop(m)
            for p in range(int(g[2]), int(g[3]) + 1):
                ma.setdefault(f"{g[1]}-{p}:{g[4]}", n)
    return ma


def _tai(url):
    rq = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(rq, timeout=40) as r:
        return r.geturl(), r.read().decode("utf-8", "replace")


def _chu(s):
    return re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", " ", s))).strip()


def tra(ma):
    """tinh_trang: A còn hiệu lực | W hết hiệu lực | ? khác | KHONG_CO (trang chuyển về ô tìm kiếm) | LOI (chưa tra được)"""
    loai = "quychuan" if ma.startswith("QCVN") else "tieuchuan"
    url = f"{WEB}/{loai}/view?sohieu=" + urllib.parse.quote(ma, safe=":/")
    kq = {"ma": ma, "url": url, "tinh_trang": "LOI", "ten": "", "thay_bang": []}
    if not ma.startswith(("TCVN", "QCVN")):                 # TCCS, TCXDVN, văn bản địa phương: VSQI không quản lý
        kq["tinh_trang"] = "KHONG_CO"; return kq
    for lan in range(2):
        try:
            cuoi, t = _tai(url); break
        except urllib.error.HTTPError as e:
            if e.code in (429, 502, 503, 504): raise BiChan(e.code)
            if lan: kq["ly_do"] = f"HTTP {e.code}"; return kq       # 500...: chưa kết luận được
        except Exception as e:
            if lan: raise BiChan(e)
        time.sleep(NGHI)
    if "/view" not in cuoi:
        kq["tinh_trang"] = "KHONG_CO"; return kq
    td = _chu((re.search(r"<title>(.*?)</title>", t, re.S) or [0, ""])[1])
    if ma.replace(" ", "").lower() not in td.replace(" ", "").lower():
        kq["tinh_trang"] = "KHONG_CO"; return kq
    kq["ten"] = td.split(" - ", 1)[1] if " - " in td else ""
    m = re.search(r"Tình trạng\s*</strong>\s*(.*?)<", t, re.S)
    v = _chu(m.group(1)) if m else ""
    kq["tinh_trang"] = v[0] if v[:1] in ("A", "W") else "?"
    kq["nguyen_van"] = v
    m = re.search(r"Thay thế bằng\s*</strong>.*?<div[^>]*>(.*?)</div>", t, re.S)
    if m:
        kq["thay_bang"] = [x.strip() for x in _chu(m.group(1)).split(",") if x.strip()]
    return kq


TEN_TT = {"A": "Còn hiệu lực", "W": "Hết hiệu lực", "?": "Không rõ", "KHONG_CO": "Không có trên VSQI", "LOI": "Chưa tra được"}


def bao_cao(kq, doi, cu_ngay, f):
    import docx
    from docx.enum.section import WD_ORIENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    d = docx.Document(); st = d.styles["Normal"]; st.font.name = "Times New Roman"; st.font.size = Pt(12)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman"); st.paragraph_format.space_after = Pt(4)
    s = d.sections[0]; s.orientation = WD_ORIENT.LANDSCAPE; s.page_width, s.page_height = Cm(29.7), Cm(21)
    s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Cm(1.5)

    def H(t, sz=13):
        p = d.add_paragraph(); r = p.add_run(t); r.bold = True; r.font.size = Pt(sz); p.paragraph_format.space_before = Pt(8); p.paragraph_format.keep_with_next = True

    def B(cot, dong, w):
        t = d.add_table(rows=1, cols=len(cot)); t.style = "Table Grid"; t.autofit = False
        for c, x, wi in zip(t.rows[0].cells, cot, w):
            c.width = Cm(wi); c.paragraphs[0].add_run(x).bold = True
            sh = OxmlElement("w:shd"); sh.set(qn("w:val"), "clear"); sh.set(qn("w:fill"), "F2F2F2"); c._tc.get_or_add_tcPr().append(sh)
        t.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
        for r in dong:
            cs = t.add_row().cells
            for c, x, wi in zip(cs, r, w):
                c.width = Cm(wi); c.text = str(x)
        for r in t.rows:
            for c in r.cells:
                for p in c.paragraphs:
                    p.paragraph_format.space_after = Pt(1)
                    for x in p.runs: x.font.size = Pt(11)
    n = lambda k: [x for x in kq.values() if x["tinh_trang"] == k]
    nay = datetime.date.today().strftime("%d/%m/%Y")
    H(f"KIỂM TRA HIỆU LỰC TIÊU CHUẨN - {nay}", 15)
    d.add_paragraph(f"Nguồn: {WEB} (tra ngày {nay}). Danh sách: Khung tiêu chuẩn của dự án và các tiêu chuẩn đang dùng, {len(kq)} mã.")
    d.add_paragraph(f"Kết quả: {len(n('A'))} còn hiệu lực; {len(n('W'))} hết hiệu lực; {len(n('KHONG_CO')) + len(n('?'))} không tra được trên VSQI; {len(n('LOI'))} chưa tra được do lỗi trang.")
    H("I. Thay đổi so với lần trước")
    if cu_ngay is None: d.add_paragraph("Đây là lần kiểm tra đầu tiên.")
    elif not doi: d.add_paragraph(f"Không có thay đổi so với lần kiểm tra ngày {cu_ngay}.")
    else: B(["Số hiệu", "Lần trước", "Lần này", "Thay thế bằng"], [[m, TEN_TT[a], TEN_TT[b], ", ".join(kq[m]["thay_bang"])] for m, a, b in doi], [5, 5, 5, 11.5])
    H("II. Tiêu chuẩn hết hiệu lực, cần thay trong khung và hồ sơ")
    dg = sorted(n("W"), key=lambda x: x["ma"])
    if dg: B(["Số hiệu", "Tên", "Thay thế bằng", "Vị trí trong khung"], [[x["ma"], x["ten"], ", ".join(x["thay_bang"]) or "VSQI không ghi", ", ".join(x["o"])] for x in dg], [4, 11, 6, 5.5])
    else: d.add_paragraph("Không có.")
    H("III. Chưa kết luận được, cần kiểm tra bằng nguồn khác")
    d.add_paragraph("Gồm TCCS, văn bản địa phương và các mã có thể ghi sai số hiệu hoặc năm. Các mã này không được coi là hết hiệu lực.")
    dg = sorted(n("KHONG_CO") + n("?") + n("LOI"), key=lambda x: x["ma"])
    if dg: B(["Số hiệu", "Lý do", "Vị trí trong khung"], [[x["ma"], TEN_TT[x["tinh_trang"]], ", ".join(x["o"])] for x in dg], [8, 7, 11.5])
    H("IV. Còn hiệu lực")
    d.add_paragraph("; ".join(sorted(x["ma"] for x in n("A"))) + ".")
    d.save(f)


def main():
    if sys.stdout is None:                                  # chạy bằng pythonw theo lịch
        RA.joinpath("du-lieu").mkdir(parents=True, exist_ok=True)
        sys.stdout = sys.stderr = open(RA / "du-lieu" / "nhat-ky.txt", "w", encoding="utf-8")
    if len(sys.argv) > 1:
        for m in sys.argv[1:]:
            try: k = tra(m)
            except BiChan as e: print(f"{m}: CHƯA TRA ĐƯỢC, trang VSQI đang chặn hoặc quá tải ({e}). Thử lại sau."); return
            print(f"{m}: {TEN_TT[k['tinh_trang']]}" + (f" -> {', '.join(k['thay_bang'])}" if k["thay_bang"] else "") + (f" | {k['ten']}" if k["ten"] else ""))
        return
    ma = danh_sach(); luu = RA / "du-lieu" / "ket-qua.json"; luu.parent.mkdir(parents=True, exist_ok=True)
    nay = datetime.date.today()
    cu = json.loads(luu.read_text(encoding="utf-8")) if luu.exists() else {"ngay_bao_cao": None, "da_bao": {}, "ket_qua": {}}
    kq = cu["ket_qua"]                                      # mã -> kết quả xác định gần nhất, có "ngay"

    def ghi():
        tam = luu.with_suffix(".tmp"); tam.write_text(json.dumps(cu, ensure_ascii=False, indent=1), encoding="utf-8"); tam.replace(luu)
    cho = [m for m in ma if m not in kq or (nay - datetime.date.fromisoformat(kq[m]["ngay"])).days >= HAN_NGAY]
    loi, i, chan = {}, 0, 0
    while i < len(cho):
        m = cho[i]
        try:
            k = tra(m)
        except BiChan as e:
            chan += 1; print(f"{datetime.datetime.now():%H:%M} bi chan ({e}) tai {m}, lan {chan}", flush=True)
            if chan > SO_LAN_CHO:
                loi.update({x: {"ma": x, "tinh_trang": "LOI", "ten": "", "thay_bang": []} for x in cho[i:]}); break
            time.sleep(CHO_503); continue
        i += 1
        if k["tinh_trang"] == "LOI": loi[m] = k
        else: kq[m] = {**k, "ngay": nay.isoformat()}
        if i % 10 == 0: ghi(); print(f"{i}/{len(cho)}", flush=True)
        if m.startswith(("TCVN", "QCVN")): time.sleep(NGHI)
    ghi()
    if len(loi) > len(ma) * 0.2:
        raise SystemExit(f"Con {len(loi)}/{len(ma)} ma chua tra duoc: chua lap bao cao, chay lai sau de tra tiep")
    bc = {m: {**(loi.get(m) or kq[m]), "o": ma[m]} for m in ma}
    xd = {m: k["tinh_trang"] for m, k in bc.items() if k["tinh_trang"] in "AW"}
    doi = [(m, cu["da_bao"][m], s) for m, s in xd.items() if m in cu["da_bao"] and cu["da_bao"][m] != s]
    f = RA / f"Hieu luc tieu chuan - {nay:%y%m%d}{' - CO THAY DOI' if doi else ''}.docx"
    if f.exists(): f = f.with_name(f.stem + f" - {datetime.datetime.now():%H%M%S}.docx")      # không ghi đè báo cáo anh đã mở, sửa
    bao_cao(bc, doi, cu["ngay_bao_cao"], f)
    cu["da_bao"].update(xd); cu["ngay_bao_cao"] = f"{nay:%d/%m/%Y}"; ghi()
    print({v: sum(k["tinh_trang"] == s for k in bc.values()) for s, v in TEN_TT.items()}, "doi:", len(doi)); print("OK", f)


if __name__ == "__main__":
    main()
