# -*- coding: utf-8 -*-
"""Truong du lieu trong bieu mau cong trinh: {duong.dan|loc}.
 - Duong dan: cong_trinh.ten, ben.chu_dau_tu.dai_dien, dot.ngay ... (dict long nhau, list theo chi so so).
 - Loc: ngay (12/12/2026), ngay_dai (ngày 12 tháng 12 năm 2026), tien (1.234.567), so_vn (1.234,5), bang_chu (số tiền bằng chữ), hoa (CHỮ HOA), hai_so (05), tuy (tuy chon: trong thi bo qua, khong bao thieu).
 - {{ va }} = dau ngoac that. Truong trong -> CHAM ("……") va ghi vao danh sach thieu.
Day la NOI DUY NHAT thay truong va do truong thieu (giao dien goi qua worker)."""
import re

CHAM = '……………'
_TR = re.compile(r'\{\{|\}\}|\{([a-z0-9_.]+)(?:\|([a-z_]+))?\}')


def lay(ctx, duong):
    v = ctx
    for k in duong.split('.'):
        if isinstance(v, dict): v = v.get(k)
        elif isinstance(v, list) and k.isdigit() and int(k) < len(v): v = v[int(k)]
        else: return None
        if v is None: return None
    return v


def _trong(v):
    return v is None or (isinstance(v, str) and not v.strip()) or v == []


def _ngay(v):
    m = re.match(r'^(\d{4})-(\d{2})-(\d{2})', str(v or ''))
    return (int(m.group(3)), int(m.group(2)), int(m.group(1))) if m else None


def so_vn(x, le=None):
    """1234.5 -> '1.234,5' (VN). le: so chu so thap phan co dinh."""
    x = float(x)
    if le is None:
        s = ('%.6f' % x).rstrip('0').rstrip('.')
    else:
        s = ('%.' + str(le) + 'f') % x
    am = s.startswith('-'); s = s.lstrip('-')
    nguyen, _, tp = s.partition('.')
    nguyen = '{:,}'.format(int(nguyen)).replace(',', '.')
    return ('-' if am else '') + nguyen + (',' + tp if tp else '')


_CS = ['không', 'một', 'hai', 'ba', 'bốn', 'năm', 'sáu', 'bảy', 'tám', 'chín']


def _ba(n, day_du):
    tr, ch, dv = n // 100, n // 10 % 10, n % 10; o = []
    if day_du or tr: o.append(_CS[tr] + ' trăm')
    if ch == 0:
        if dv and (day_du or tr): o.append('lẻ')
    elif ch == 1: o.append('mười')
    else: o.append(_CS[ch] + ' mươi')
    if dv:
        if dv == 1 and ch > 1: o.append('mốt')
        elif dv == 5 and ch > 0: o.append('lăm')
        elif dv == 4 and ch > 1: o.append('tư')
        else: o.append(_CS[dv])
    return ' '.join(o)


def bang_chu(x):
    n = int(round(float(x)))
    if n == 0: return 'Không đồng'
    am = n < 0; n = abs(n)
    nhom = []
    while n: nhom.append(n % 1000); n //= 1000
    ten = ['', ' nghìn', ' triệu', ' tỷ', ' nghìn tỷ', ' triệu tỷ']
    o = []
    for i in range(len(nhom) - 1, -1, -1):
        g = nhom[i]
        if g == 0: continue
        o.append(_ba(g, i < len(nhom) - 1) + ten[i])
    s = ' '.join(o).strip()
    s = ('âm ' if am else '') + s + ' đồng'
    return s[0].upper() + s[1:]


def dinh(v, loc):
    if loc is None:
        if isinstance(v, float) and v.is_integer(): return str(int(v))
        return str(v)
    if loc in ('ngay', 'ngay_dai'):
        d = _ngay(v)
        if not d: return str(v)
        return ('%02d/%02d/%d' % d) if loc == 'ngay' else ('ngày %d tháng %d năm %d' % d)
    if loc == 'tien': return so_vn(round(float(v)), 0)
    if loc == 'so_vn': return so_vn(v)
    if loc == 'bang_chu': return bang_chu(v)
    if loc == 'hoa': return str(v).upper()
    if loc == 'hai_so': return '%02d' % int(float(v))
    raise ValueError('Bộ lọc không hỗ trợ: |%s' % loc)


def thay(chu, ctx, thieu=None, noi=''):
    """Thay moi truong trong `chu`. thieu: list nhan (truong, noi) cho truong trong."""
    def f(m):
        t = m.group(0)
        if t == '{{': return '{'
        if t == '}}': return '}'
        v = lay(ctx, m.group(1))
        if m.group(2) == 'tuy': return '' if _trong(v) else dinh(v, None)       # truong tuy chon: trong -> rong, khong bao thieu
        if _trong(v):
            if thieu is not None: thieu.append((m.group(1), noi))
            return CHAM
        try: return dinh(v, m.group(2))
        except (ValueError, TypeError):
            if thieu is not None: thieu.append((m.group(1) + '|' + (m.group(2) or ''), noi))
            return CHAM
    return _TR.sub(f, str(chu))


def cac_truong(chu):
    return [m.group(1) for m in _TR.finditer(str(chu)) if m.group(1)]
