# -*- coding: utf-8 -*-
"""Chuyen chu tieng Viet ma TCVN3 (ABC) va VNI-Windows (trich tu PDF / DWG) sang Unicode.

Tu nhan dang ma theo tung dong:
  - dong co ky tu > U+00FF  -> da la Unicode, giu nguyen
  - dong co ky tu chi TCVN3 moi dung (vd ¸ µ ¶ · ¹ ¨ © ® ª « ¬) -> TCVN3
  - con lai co dau kieu VNI (vd ÖÔÙ, eá, ñ) -> VNI

Dung:
  python -I chuyen-ma-viet.py <file_vao.txt> [file_ra.txt]   (khong co file_ra: ghi de <file_vao>.u.txt)
  hoac import: from chuyen_ma_viet import sang_unicode
"""
import re
import sys

# ---------------- TCVN3 (ABC) ----------------
_TCVN3 = {
    '¸': 'á', 'µ': 'à', '¶': 'ả', '·': 'ã', '¹': 'ạ',
    '¨': 'ă', '¾': 'ắ', '»': 'ằ', '¼': 'ẳ', '½': 'ẵ', 'Æ': 'ặ',
    '©': 'â', 'Ê': 'ấ', 'Ç': 'ầ', 'È': 'ẩ', 'É': 'ẫ', 'Ë': 'ậ',
    '®': 'đ',
    'Ð': 'é', 'Ì': 'è', 'Î': 'ẻ', 'Ï': 'ẽ', 'Ñ': 'ẹ',
    'ª': 'ê', 'Õ': 'ế', 'Ò': 'ề', 'Ó': 'ể', 'Ô': 'ễ', 'Ö': 'ệ',
    'Ý': 'í', '×': 'ì', 'Ø': 'ỉ', 'Ü': 'ĩ', 'Þ': 'ị',
    'ã': 'ó', 'ß': 'ò', 'á': 'ỏ', 'â': 'õ', 'ä': 'ọ',
    '«': 'ô', 'è': 'ố', 'å': 'ồ', 'æ': 'ổ', 'ç': 'ỗ', 'é': 'ộ',
    '¬': 'ơ', 'í': 'ớ', 'ê': 'ờ', 'ë': 'ở', 'ì': 'ỡ', 'î': 'ợ',
    'ó': 'ú', 'ï': 'ù', 'ñ': 'ủ', 'ò': 'ũ', 'ô': 'ụ',
    '\xad': 'ư', 'ø': 'ứ', 'õ': 'ừ', 'ö': 'ử', '÷': 'ữ', 'ù': 'ự',
    'ý': 'ý', 'ú': 'ỳ', 'û': 'ỷ', 'ü': 'ỹ', 'þ': 'ỵ',
    '¡': 'Ă', '¢': 'Â', '§': 'Đ', '£': 'Ê', '¤': 'Ô', '¥': 'Ơ', '¦': 'Ư',
}
_TCVN3_RIENG = set('¸µ¶·¹¨¾»¼½©®ª«¬\xad×ßçþ¡¢§£¤¥¦÷Þ')

# ---------------- VNI-Windows ----------------
_DAU5 = 'sfrxj'  # sac huyen hoi nga nang
_VN = {  # nguyen am -> (khong dau, sac, huyen, hoi, nga, nang)
    'a': 'aáàảãạ', 'ă': 'ăắằẳẵặ', 'â': 'âấầẩẫậ', 'e': 'eéèẻẽẹ', 'ê': 'êếềểễệ',
    'o': 'oóòỏõọ', 'ô': 'ôốồổỗộ', 'ơ': 'ơớờởỡợ', 'u': 'uúùủũụ', 'ư': 'ưứừửữự',
    'y': 'yýỳỷỹỵ', 'i': 'iíìỉĩị',
}


def _vni_bang():
    m = {}
    thuong = {'tone': 'ùøûõï', 'mu': 'âáàåãä', 'trang': 'êéèúüë'}
    hoa = {'tone': 'ÙØÛÕÏ', 'mu': 'ÂÁÀÅÃÄ', 'trang': 'ÊÉÈÚÜË'}
    for bang, up in ((thuong, False), (hoa, True)):
        def U(s):
            return s.upper() if up else s
        # a, e, o, u, y + dau thanh
        for v in 'aeouy':
            for k, c in enumerate(bang['tone']):
                m[U(v) + c] = U(_VN[v][k + 1])
        # a/e/o + mu (â ê ô) va dau thanh tren mu
        for v, vm in (('a', 'â'), ('e', 'ê'), ('o', 'ô')):
            for k, c in enumerate(bang['mu']):
                m[U(v) + c] = U(_VN[vm][k])
        # a + trang (ă)
        for k, c in enumerate(bang['trang']):
            m[U('a') + c] = U(_VN['ă'][k])
        # ơ (ô), ư (ö) + dau thanh
        for kyhieu, vm in (('ô', 'ơ'), ('ö', 'ư')):
            for k, c in enumerate(bang['tone']):
                m[U(kyhieu) + c] = U(_VN[vm][k + 1])
    don = {'ñ': 'đ', 'Ñ': 'Đ', 'ô': 'ơ', 'Ô': 'Ơ', 'ö': 'ư', 'Ö': 'Ư',
           'í': 'í', 'ì': 'ì', 'æ': 'ỉ', 'ó': 'ĩ', 'ò': 'ị', 'î': 'ỵ',
           'Í': 'Í', 'Ì': 'Ì', 'Æ': 'Ỉ', 'Ó': 'Ĩ', 'Ò': 'Ị', 'Î': 'Ỵ'}
    return m, don


_VNI2, _VNI1 = _vni_bang()
_VNI = dict(_VNI1, **_VNI2)
# mot luot duy nhat, cum 2 ky tu truoc: tranh chuyen lai ky tu vua chuyen (vd OÂ -> Ô roi Ô -> Ơ)
_RE_VNI = re.compile('|'.join(sorted(map(re.escape, _VNI), key=len, reverse=True)))
_VNI_DAU = set('ùøûõïâáàåãäêéèúüëñÑöÖôÔÙØÛÕÏÂÁÀÅÃÄÊÉÈÚÜË')
_VNI_BO = set('ùøûõïâáàåãäêéèúüëÙØÛÕÏÂÁÀÅÃÄÊÉÈÚÜË')  # ky tu bo dau VNI: luon dung sau nguyen am
_NGUYEN_AM = set('aeouyAEOUYôöÔÖ')
_HOA_TCVN3 = set('ÖÔÑÒÓÕÌÎÏÆÊÇÈÉËÐÝØ')


def tcvn3(s):
    return ''.join(_TCVN3.get(c, c) for c in s)


def vni(s):
    return _RE_VNI.sub(lambda m: _VNI[m.group(0)], s)


def _sai_kieu_vni(dong):
    """Dau hieu dong khong phai VNI: ky tu bo dau dung sau phu am, hoac chu hoa VNI dinh sau chu thuong."""
    for i, c in enumerate(dong):
        truoc = dong[i - 1] if i else ' '
        if c in _VNI_BO and truoc not in _NGUYEN_AM:
            return True
        if c in _HOA_TCVN3 and truoc.isascii() and truoc.islower():
            return True
    return False


def nhan_dang(dong):
    if any(ord(c) > 0xFF for c in dong):
        return 'unicode'
    if any(c in _TCVN3_RIENG for c in dong):
        return 'tcvn3'
    if any(c in _VNI_DAU for c in dong):
        return 'tcvn3' if _sai_kieu_vni(dong) else 'vni'
    return 'ascii'


def sang_unicode(text):
    ra = []
    for dong in text.split('\n'):
        loai = nhan_dang(dong)
        ra.append(tcvn3(dong) if loai == 'tcvn3' else vni(dong) if loai == 'vni' else dong)
    return '\n'.join(ra)


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    vao = sys.argv[1]
    ra = sys.argv[2] if len(sys.argv) > 2 else re.sub(r'\.txt$', '', vao) + '.u.txt'
    with open(vao, encoding='utf-8') as f:
        t = f.read()
    with open(ra, 'w', encoding='utf-8') as f:
        f.write(sang_unicode(t))
    print('Da ghi', ra)
