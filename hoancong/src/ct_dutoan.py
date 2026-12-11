# -*- coding: utf-8 -*-
"""Nhap khoi luong tu file du toan / bang gia hop dong (.xlsx/.xlsm/.xls).
doc_sheet(...) -> danh sach sheet; doan_cot(...) -> goi y cot; nhap(...) -> dong khoi luong (co id on dinh)."""
import io, re, unicodedata
import ct_model as M

KHOA = {'stt': ('stt', 'tt', 'so tt', 'so thu tu'),
        'ma': ('ma hieu', 'ma cong viec', 'ma dinh muc', 'ma hieu dinh muc', 'ma'),
        'noi_dung': ('noi dung cong viec', 'noi dung', 'ten cong viec', 'hang muc cong viec', 'danh muc cong viec', 'ten vat tu', 'dien giai', 'hang muc', 'cong viec'),
        'dv': ('don vi tinh', 'don vi', 'dvt', 'dv'),
        'kl': ('khoi luong', 'kl', 'so luong')}


def _k(s):
    s = unicodedata.normalize('NFD', str(s or '').lower()).replace('đ', 'd')
    s = ''.join(c for c in s if unicodedata.category(c) != 'Mn')
    return re.sub(r'[^a-z0-9]+', ' ', s).strip()


class Bang:
    """Doc file -> {sheet: luoi gia tri (list dong)}; o gop lay gia tri o tren-trai; bo dong/cot an; cong thuc -> gia tri."""
    def __init__(self, du_lieu, ten_file):
        ten = (ten_file or '').lower(); self.loi = []; self.sheet = {}
        try:
            if ten.endswith('.xls'): self._xls(du_lieu)
            else: self._xlsx(du_lieu)
        except ValueError: raise
        except Exception as e:
            raise ValueError('Không đọc được file dự toán "%s": %s. Nếu là file .xls cũ, thử lưu lại dạng .xlsx.' % (ten_file, e))
        if not self.sheet: raise ValueError('File dự toán không có sheet nào có dữ liệu')

    def _xlsx(self, b):
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(b), data_only=False, keep_links=False)
        wv = openpyxl.load_workbook(io.BytesIO(b), data_only=True, keep_links=False)
        EV = None
        for ws in wb.worksheets:
            if ws.sheet_state != 'visible': continue
            wsv = wv[ws.title]
            gop = {}
            for m in ws.merged_cells.ranges:
                for r in range(m.min_row, m.max_row + 1):
                    for c in range(m.min_col, m.max_col + 1):
                        if (r, c) != (m.min_row, m.min_col): gop[(r, c)] = None
            an_c = {i for i in range(1, ws.max_column + 1) if ws.column_dimensions[_L(i)].hidden}
            luoi = []
            for r in range(1, min(ws.max_row, 20000) + 1):
                if ws.row_dimensions[r].hidden: continue
                dong = []
                for c in range(1, min(ws.max_column, 60) + 1):
                    if c in an_c: continue
                    if (r, c) in gop: dong.append(None); continue
                    v = wsv.cell(r, c).value; f = ws.cell(r, c).value
                    if v is None and isinstance(f, str) and f.startswith('='):
                        if EV is None:
                            import xuat_pdf; EV = xuat_pdf.TinhCongThuc(wb)
                        try: v = EV.gia_tri(ws.title, r, c)
                        except Exception: v = None
                        if v is None: self.loi.append('%s!%s%d: công thức không tính được (%s) — nhập tay khối lượng' % (ws.title, _L(c), r, f[:40]))
                    dong.append(v)
                luoi.append(dong)
            if any(any(x not in (None, '') for x in d) for d in luoi): self.sheet[ws.title] = luoi

    def _xls(self, b):
        import xlrd
        wb = xlrd.open_workbook(file_contents=b, formatting_info=False)
        for sh in wb.sheets():
            luoi = [[(None if sh.cell_type(r, c) in (0, 6) else sh.cell_value(r, c)) for c in range(min(sh.ncols, 60))] for r in range(min(sh.nrows, 20000))]
            if any(any(x not in (None, '') for x in d) for d in luoi): self.sheet[sh.name] = luoi


def _L(i):
    from openpyxl.utils import get_column_letter
    return get_column_letter(i)


def doan_cot(luoi):
    """Tim dong tieu de (1-2 dong) + cot -> {'dong_tieu_de': r, 'dong_dau': dong du lieu dau (0-based), 'cot': {truong: c}}."""
    best = None
    for r in range(min(len(luoi), 40)):
        if not any(any(_k(x) == k or _k(x).startswith(k + ' ') for k in KHOA['noi_dung']) for x in luoi[r]): continue   # tieu de "noi dung" nam o chinh dong r
        cot = {}
        for c in range(len(luoi[r])):
            t = _k(luoi[r][c]) + ' ' + (_k(luoi[r + 1][c]) if r + 1 < len(luoi) and c < len(luoi[r + 1]) else '')
            t = t.strip()
            for truong, ks in KHOA.items():
                if truong in cot: continue
                if any(t == k or t.startswith(k + ' ') for k in ks):
                    cot[truong] = c; break
        if 'noi_dung' in cot and ('kl' in cot or 'dv' in cot):
            sc = len(cot)
            if not best or sc > best[0]: best = (sc, r, cot)
    if not best: return None
    r = best[1] + 1
    while r < len(luoi):                                  # bo dong tieu de thu 2 / dong danh so cot (1, 2, 3...) / dong trong
        o = [x for x in luoi[r] if x not in (None, '')]
        nd = luoi[r][best[2]['noi_dung']] if best[2]['noi_dung'] < len(luoi[r]) else None
        if not o or (nd in (None, '') and all(not isinstance(x, str) or len(x) < 25 for x in o) and not any(isinstance(x, (int, float)) and x > 50 for x in o)) \
                or all(re.fullmatch(r'\(?\d{1,2}\)?', str(x).strip().rstrip('.0') or '0') for x in o):
            r += 1; continue
        break
    return {'dong_tieu_de': best[1], 'dong_dau': r, 'cot': best[2]}


def _so(v):
    if v is None or v == '': return None
    if isinstance(v, (int, float)) and not isinstance(v, bool): return float(v)
    s = str(v).strip().replace(' ', '')
    if re.fullmatch(r'-?\d{1,3}(\.\d{3})+(,\d+)?', s): s = s.replace('.', '').replace(',', '.')        # 1.234,5
    elif re.fullmatch(r'-?\d+,\d+', s): s = s.replace(',', '.')                                       # 12,5
    elif re.fullmatch(r'-?\d{1,3}(,\d{3})+(\.\d+)?', s): s = s.replace(',', '')                        # 1,234.5
    try: return float(s)
    except ValueError: return None


def nhap(luoi, cot, dong_dau):
    """luoi + cot {truong: chi so} + dong du lieu dau tien -> [{id, stt, ma, noi_dung, dv, kl_tk, kl_tt, nhom}]"""
    out = []
    g = lambda d, t: (d[cot[t]] if t in cot and cot[t] < len(d) else None)
    for d in luoi[dong_dau:]:
        nd = g(d, 'noi_dung'); nd = '' if nd is None else re.sub(r'\s+', ' ', str(nd)).strip()
        if not nd: continue
        stt = g(d, 'stt'); stt = '' if stt is None else (str(int(stt)) if isinstance(stt, float) and stt.is_integer() else str(stt).strip())
        dv = g(d, 'dv'); dv = '' if dv is None else str(dv).strip()
        kl = _so(g(d, 'kl'))
        if re.fullmatch(r'(tong cong|cong|tong|thanh tien).*', _k(nd)) and kl is None: continue
        if not dv and kl is None:
            out.append({'id': M.ma(), 'nhom': True, 'stt': stt, 'noi_dung': nd}); continue
        out.append({'id': M.ma(), 'stt': stt, 'ma': '' if g(d, 'ma') is None else str(g(d, 'ma')).strip(), 'noi_dung': nd,
                    'dv': dv, 'kl_tk': kl, 'kl_tt': None})
    return out


def ghep_lai(cu, moi):
    """Nhap lai du toan: giu id (va kl thuc te) cua dong cu trung noi dung + don vi -> dot nghiem thu khong hong."""
    idx = {}
    for x in cu:
        idx.setdefault((_k(x.get('noi_dung')), _k(x.get('dv')), bool(x.get('nhom'))), []).append(x)
    for x in moi:
        k = (_k(x.get('noi_dung')), _k(x.get('dv')), bool(x.get('nhom')))
        if idx.get(k):
            o = idx[k].pop(0); x['id'] = o['id']
            if o.get('kl_tt') is not None: x['kl_tt'] = o['kl_tt']
            o['_khop'] = True
    tay = [dict((k, v) for k, v in x.items() if k != '_khop') for x in cu if x.get('nguon') == 'tay' and not x.get('_khop')]
    for x in cu: x.pop('_khop', None)
    return moi + tay                                   # dong nhap tay khong co trong file: giu lai o cuoi
