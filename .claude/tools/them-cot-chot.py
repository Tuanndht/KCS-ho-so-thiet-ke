# -*- coding: utf-8 -*-
"""Thêm cột "Chốt đề nghị chỉnh sửa" ngay sau cột "Kiểm tra" vào phiếu KCS vừa tạo bằng tao-phieu-kcs.ps1.

  python -X utf8 them-cot-chot.py "<phieu.json>" "<phieu.docx>"

Lấy nội dung cột từ trường "chot" của từng lỗi trong JSON. Thứ tự lỗi xếp A, B, C, NV như tao-phieu-kcs.ps1.
"""
import sys, re, json, zipfile, os
from xml.sax.saxutils import escape
W = [620, 4858, 3800, 4258, 800, 800]
if len(sys.argv) < 3:
    raise SystemExit(__doc__)
J, F = sys.argv[1:3]
if os.path.exists(os.path.join(os.path.dirname(F), '~$' + os.path.basename(F)[2:])):
    raise SystemExit('File đang mở trong Word, đóng file rồi chạy lại.')
TT = {'A': 1, 'B': 2, 'C': 3, 'NV': 4}
loi = sorted(json.load(open(J, encoding='utf-8-sig'))['loi'], key=lambda x: TT.get(str(x.get('muc', '')).strip().upper(), 9))
z = zipfile.ZipFile(F)
parts = [(i, z.read(i.filename)) for i in z.infolist()]
z.close()
x = next(b for i, b in parts if i.filename == 'word/document.xml').decode('utf8')
if 'Chốt đề nghị chỉnh sửa' in x:
    raise SystemExit('Phiếu đã có cột chốt.')
i = x.index('Nội dung lỗi</w:t>')
s, e = x.rfind('<w:tbl>', 0, i), x.index('</w:tbl>', i) + 8
n = -1


def dat(c, v):
    return re.sub(r'(<w:t(?: [^>]*)?>)[^<]*(</w:t>)', lambda m: m[1] + escape(v) + m[2], c, count=1)


def hang(m):
    global n
    n += 1
    r = m[0]
    cs = re.findall(r'<w:tc>.*?</w:tc>', r, re.S)
    if len(cs) != 5:
        raise SystemExit(f'Hàng {n} có {len(cs)} ô, mẫu phiếu đã đổi.')
    mau = re.sub(r'(<w:t(?: [^>]*)?>)[^<]*(</w:t>)', r'\1\2', re.sub(r'<w:br ?/>', '', cs[2]))
    cs.insert(3, dat(mau, 'Chốt đề nghị chỉnh sửa' if n == 0 else loi[n - 1].get('chot', '')))
    cs = [re.sub(r'(<w:tcW w:w=")\d+', r'\g<1>%d' % w, c, count=1) for c, w in zip(cs, W)]
    return r[:r.index('<w:tc>')] + ''.join(cs) + r[r.rindex('</w:tc>') + 7:]


t = re.sub(r'<w:tr[ >].*?</w:tr>', hang, x[s:e], flags=re.S)
if n != len(loi):
    raise SystemExit(f'Phiếu có {n} lỗi, JSON có {len(loi)} lỗi: không khớp.')
t = re.sub(r'<w:tblGrid>.*?</w:tblGrid>', '<w:tblGrid>' + ''.join(f'<w:gridCol w:w="{w}" />' for w in W) + '</w:tblGrid>', t, flags=re.S)
x = x[:s] + t + x[e:]
with zipfile.ZipFile(F, 'w', zipfile.ZIP_DEFLATED) as q:
    for i, b in parts:
        q.writestr(i.filename, x.encode('utf8') if i.filename == 'word/document.xml' else b)
print(f'OK: thêm cột chốt, {n} dòng: {F}')
