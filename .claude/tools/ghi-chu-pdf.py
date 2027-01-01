# -*- coding: utf-8 -*-
"""Ghi chú KCS lên BẢN SAO file PDF (bảng tính, bản vẽ): khung đỏ tại chỗ cần sửa, lời ghi ở lề phải mở rộng, mục lục bấm được.

  python -X utf8 ghi-chu-pdf.py --dong "<goc.pdf>" 10,24,28      # liệt kê dòng chữ kèm tọa độ y, x để điền "tim"
  python -X utf8 ghi-chu-pdf.py "<ghi-chu.json>" [--ghi-de]

JSON (UTF-8): {"file":"<goc.pdf>", "out":"<... - KCS ghi chu.pdf>", "co":0.12,
  "ghi_chu":[{"trang":24, "muc":2, "cap":"A", "noi_dung":"Sửa thành <b>157,08</b>", "tim":[["314.16",521]]}]}
- trang: trang PDF (từ 1). muc, cap: số mục và mức trong phiếu KCS.
- tim: [chữ, y] khoanh đúng chữ đó gần y; thêm "ROW" = cả dòng, "ALL" = mọi ô cùng chữ trên dòng, "ALL:3" = 3 ô đầu.
  Trang ảnh quét không có chữ: dùng "khung":[[x0,y0,x1,y1]] thay cho tim.
- co: phần co mép trên khung (0.12; phông TCVN3 / .VnArial cần khoảng 0.36 để không đè dòng trên).
"""
import sys, os, re, html, json, warnings
warnings.filterwarnings('ignore')
import fitz
RED, LE = (.85, 0, 0), 215
CSS = ("@font-face{font-family:T;src:url(times.ttf)}@font-face{font-family:T;font-weight:bold;src:url(timesbd.ttf)}"
       "*{font-family:T;font-size:9.5pt;line-height:1.12;margin:0;color:#b00000}")
ARCH = fitz.Archive(r'C:\Windows\Fonts')


def chu_tron(s):
    return html.unescape(re.sub('<[^>]+>', '', re.sub(r'<br ?/?>', '\n', s)))


def liet_ke(f, trang):
    d = fitz.open(f)
    for n in trang:
        print('## trang', n)
        rows = {}
        for w in d[n - 1].get_text('words'):
            rows.setdefault(round(w[3] / 3), []).append(w)
        for k in sorted(rows):
            print(' | '.join(f'{w[4]} [{int(w[1])},{int(w[0])}]' for w in sorted(rows[k])))


def tim(ws, spec, n):
    t, y = spec[0], spec[1]
    mode = spec[2] if len(spec) > 2 else ''
    c = [w for w in ws if w[4] == t and abs(w[1] - y) <= 12]
    if not c:
        raise SystemExit(f'Trang {n}: không thấy {spec}')
    b = min(c, key=lambda w: abs(w[1] - y))
    if mode.startswith('ALL'):
        r = sorted((fitz.Rect(w[:4]) for w in c if abs(w[1] - b[1]) < 2), key=lambda r: r.x0)
        return r[:int(mode[4:])] if ':' in mode else r
    if mode == 'ROW':
        R = fitz.Rect(b[:4])
        for w in ws:
            if abs((w[1] + w[3]) / 2 - (b[1] + b[3]) / 2) < 5:
                R |= fitz.Rect(w[:4])
        return [R]
    return [fitz.Rect(max((w for w in c if abs(w[1] - b[1]) < 2), key=lambda w: w[0])[:4])]


def ghi(cfg, ghi_de):
    src, out = os.path.abspath(cfg['file']), os.path.abspath(cfg['out'])
    if os.path.normcase(src) == os.path.normcase(out):
        raise SystemExit('Không ghi đè hồ sơ gốc.')
    if os.path.exists(out) and not ghi_de:
        raise SystemExit('Đã có ' + out + ' - kiểm anh đã sửa chưa, rồi dùng --ghi-de hoặc đổi tên.')
    d = fitz.open(src)
    toc, new, N, khung = d.get_toc(), [], cfg['ghi_chu'], 0
    for n in sorted({x['trang'] for x in N}):
        pg = d[n - 1]
        if pg.rotation or pg.rect.x0 or pg.rect.y0:
            raise SystemExit(f'Trang {n} bị xoay hoặc lệch gốc, chưa hỗ trợ.')
        ws, W, H = pg.get_text('words'), pg.rect.width, pg.rect.height
        pg.clean_contents()
        pg.set_mediabox(fitz.Rect(0, 0, W + LE, H))
        it, y = [], 8
        for x in N:
            if x['trang'] != n:
                continue
            co = cfg.get('co', .12)
            rs = [fitz.Rect(r.x0, r.y0 + co * r.height, r.x1, r.y1) for s in x.get('tim', []) for r in tim(ws, s, n)]
            rs += [fitz.Rect(k) for k in x.get('khung', [])]
            it.append((min(r.y0 for r in rs), x, rs))
        it.sort(key=lambda i: i[0])
        pos = []
        for y0, x, rs in it:
            h = f"<p><b>Mục {x['muc']} ({x['cap']})</b>: {x['noi_dung']}</p>"
            q = fitz.open().new_page(width=LE - 22, height=700)
            du, _ = q.insert_htmlbox(fitz.Rect(0, 0, LE - 22, 700), h, css=CSS, archive=ARCH)
            pos.append([max(y0 - 4, y), 708 - du, h])
            y = pos[-1][0] + pos[-1][1] + 6
        lim = H - 6
        for k in reversed(pos):                       # đẩy lên khi tràn cuối trang
            k[0] = min(k[0], lim - k[1])
            lim = k[0] - 6
        if pos[0][0] < 0:
            raise SystemExit(f'Trang {n}: quá nhiều ghi chú, rút gọn bớt.')
        for (y0, x, rs), (by, bh, h) in zip(it, pos):
            box = fitz.Rect(W + 6, by, W + LE - 6, by + bh)
            pg.draw_rect(box, color=RED, fill=(1, .97, .85), width=.8)
            pg.insert_htmlbox(fitz.Rect(box.x0 + 5, box.y0 + 3, box.x1 - 5, box.y1 + 4), h, css=CSS, archive=ARCH)
            nhan, loi = f"Mục {x['muc']} ({x['cap']})", chu_tron(x['noi_dung'])
            for r in rs:
                a = pg.add_rect_annot(r + (-2, -1, 2, 1))
                a.set_colors(stroke=RED)
                a.set_border(width=1.2)
                a.set_info(title='KCS', subject=nhan, content=f'{nhan}: {loi}')
                a.update()
                khung += 1
            r0 = rs[0]                                # đường nối đi sát đáy ô, không gạch ngang số
            last = max(rs, key=lambda r: (r.y0 < r0.y0 + 3, r.x1)) + (-2, -1, 2, 1)
            my = last.y1
            pg.draw_line((last.x1, my), (W - 8, my), color=RED, width=.5, stroke_opacity=.6)
            pg.draw_line((W - 8, my), (box.x0, min(max(my, box.y0 + 6), box.y1 - 4)), color=RED, width=.5, stroke_opacity=.6)
            new.append([2, f"Tr.{n} - {nhan}: " + loi.replace('\n', ' ')[:70], n])
    d.set_toc(toc + [[1, 'GHI CHÚ KCS', new[0][2]]] + new)
    d.save(out, garbage=4, deflate=True)
    print(f"OK: {out}\n{len(N)} ghi chú, {khung} khung, {len({x['trang'] for x in N})} trang")


if __name__ == '__main__':
    a = sys.argv[1:]
    if not a:
        print(__doc__)
    elif a[0] == '--dong':
        liet_ke(a[1], [int(i) for i in a[2].split(',')])
    else:
        ghi(json.load(open(a[0], encoding='utf-8-sig')), '--ghi-de' in a)
