# Danh mục tài sản chiếu sáng theo từng tủ (tab "Tài sản theo tủ").
# Chuyển từ skill danh-muc-tai-san-chieu-sang-theo-tu v1.0 (build.py, inject.py, report.py) sang hàm thuần bytes -> bytes,
# chạy được trong Pyodide: KHÔNG dùng lxml (sheet do openpyxl dựng đọc bằng xml.etree; khung workbook/styles của file nguồn
# sửa ở mức CHUỖI để giữ nguyên khai báo namespace, mc:Ignorable, extLst…). Quy tắc điền giữ nguyên skill (chốt 17/12/2026).
import io, re, math, copy, datetime, zipfile, unicodedata, html
import xml.etree.ElementTree as ET
import openpyxl
from openpyxl.styles import PatternFill, Alignment, Font, Border, Side
from openpyxl.utils import get_column_letter as CL

PRICE = 'Bảng giá ước tính'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
N = '{%s}' % NS
RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
ET.register_namespace('', NS); ET.register_namespace('r', RNS)
YEL = 'FFFFFF00'
NOFILL = PatternFill(fill_type=None)

# cột nguồn -> dòng mẫu (cột H)
MAP = {11: 'G', 12: 'H', 13: 'I', 14: 'J', 15: 'K', 16: 'L', 17: 'M', 18: 'N', 19: 'O', 20: 'P', 21: 'Q',
       22: 'R', 24: 'S', 25: 'T', 27: 'U', 28: 'V', 29: 'W', 31: 'X', 32: 'Y', 33: 'Z', 35: 'AA', 36: 'AB', 37: 'AC',
       38: 'AD', 40: 'AE', 41: 'AF', 42: 'AG', 43: 'AH', 44: 'AI', 45: 'AJ', 46: 'AK', 47: 'AL', 48: 'AM', 49: 'AN', 50: 'AO'}
SUMROWS = {23: [24, 25], 26: [27, 28, 29], 30: [31, 32, 33], 34: [35, 36, 37], 39: [40, 41, 42, 43]}
PRICED = [13, 14, 16, 17, 18, 19, 20, 24, 25, 27, 28, 29, 31, 32, 33, 35, 36, 37, 40, 41, 42, 43, 44, 45, 46, 47, 49, 50]
LSUM = {12: [13, 14], 15: [16, 17, 18, 19, 20, 21], 23: [24, 25], 26: [27, 28, 29], 30: [31, 32, 33], 34: [35, 36, 37],
        22: [23, 26, 30, 34], 39: [40, 41, 42, 43], 38: [39, 44, 45, 46, 47], 48: [49, 50], 51: [12, 15, 22, 38, 48]}
LOAI_TT = ['Thiếu năm', 'Thiếu mã PE', 'Thiếu địa chỉ tủ', 'Trùng mã PE', 'Tổng lệch cộng thành phần', 'Dòng tủ lệch tổng đoạn con', 'Ngày lắp đặt gõ dạng số']


class LoiDuLieu(Exception):
    """Lỗi bố cục file (mẫu/nguồn) — báo người dùng, không sinh file."""


def _has(v, kw): return isinstance(v, str) and kw.lower() in v.lower()
def num(v): return v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0


def _mo(b, ten, **kw):
    try: return openpyxl.load_workbook(io.BytesIO(b), **kw)
    except Exception as e: raise LoiDuLieu('Không đọc được %s (%s). Chọn đúng file .xlsx.' % (ten, e.__class__.__name__))


def sheet_phuong(srcwb):
    return [w.title for w in srcwb if w.sheet_state == 'visible' and re.match(r'\d+\.', w.title)]


def kiem_mau(mau):
    """Kiểm file mẫu ngay khi chọn (sheet, bố cục dòng 11/50/51)."""
    wb = _mo(mau, 'file mẫu')
    for s in ('Danh muc tai san', PRICE):
        if s not in wb.sheetnames: raise LoiDuLieu('File mẫu thiếu sheet "%s" — chọn đúng file mẫu Danh mục tài sản.' % s)
    w0 = wb['Danh muc tai san']
    if not (_has(w0['B11'].value, 'chiều dài') and _has(w0['B50'].value, 'ngầm') and _has(w0['B51'].value, 'TỔNG CỘNG')):
        raise LoiDuLieu('File mẫu không đúng bố cục đã biết (ô B11 "chiều dài", B50 "ngầm", B51 "TỔNG CỘNG").')
    return True


def kiem_bo_cuc(srcwb, wb=None, sheets=None):
    if wb is not None:
        for s in ('Danh muc tai san', PRICE):
            if s not in wb.sheetnames: raise LoiDuLieu('File mẫu thiếu sheet "%s".' % s)
        w0 = wb['Danh muc tai san']
        if not (_has(w0['B11'].value, 'chiều dài') and _has(w0['B50'].value, 'ngầm') and _has(w0['B51'].value, 'TỔNG CỘNG')):
            raise LoiDuLieu('File mẫu không đúng bố cục đã biết (ô B11 "chiều dài", B50 "ngầm", B51 "TỔNG CỘNG").')
    sheets = sheet_phuong(srcwb) if sheets is None else sheets
    if not sheets: raise LoiDuLieu('File nguồn không có sheet phường (tên dạng "25.Tên phường") đang hiện.')
    return sheets, {x: Luoi(srcwb[x], x) for x in sheets}          # Luoi tự nhận diện + kiểm cột theo tiêu đề


HUONG = {
    'Thiếu năm': 'Bổ sung ngày lắp đặt tủ (cột ngày/năm lắp đặt tủ) trong sheet phường rồi chạy lại',
    'Năm lắp đặt bất thường': 'Kiểm lại ngày lắp đặt (trước 1975 hoặc sau năm hiện tại)',
    'Ngày lắp đặt sai định dạng': 'Gõ lại ngày dạng dd/mm/yyyy hoặc định dạng ngày',
    'Ngày lắp đặt gõ dạng số': 'Gõ lại ô ngày lắp đặt dạng ngày (đang là số định dạng ngày)',
    'Thiếu mã PE': 'Bổ sung mã PE của tủ (cột Mã PE)',
    'Trùng mã PE': 'Kiểm lại mã PE: một tủ chỉ được lập 1 biểu',
    'Thiếu địa chỉ tủ': 'Bổ sung địa chỉ tủ (cột Địa chỉ)',
    'Thiếu tên tuyến': 'Bổ sung tên tuyến đường (cột Tuyến đường) của dòng tủ',
    'Thiếu lý trình': 'Bổ sung lý trình (cột Lý trình) của đoạn tuyến',
    'Tủ không có đoạn tuyến': 'Kiểm lại: dòng tủ không có đoạn tuyến con bên dưới',
    'Tủ thiếu tên (không lập biểu)': 'Bổ sung tên tủ (cột Tên tủ) rồi chạy lại — tủ này chưa có biểu',
    'Dòng không thuộc tủ nào': 'Dòng có số liệu nằm ngoài tủ nào — kiểm lại vị trí dòng trong sheet phường',
    'Số lượng dạng chữ': 'Ô số lượng đang là chữ (tính là 0) — gõ lại dạng số',
    'Số âm': 'Kiểm lại số lượng âm',
    'Số lẻ ở cột đếm': 'Đèn/trụ/cần/trạm phải là số nguyên — kiểm lại',
    'Tổng lệch cộng thành phần': 'Kiểm lại cột tổng và các cột thành phần trong sheet phường',
    'Dòng tủ lệch tổng đoạn con': 'Kiểm lại số liệu dòng tủ và các đoạn tuyến con',
    'Đơn giá trống': 'Bổ sung đơn giá trong sheet "Bảng giá ước tính" của file mẫu',
    'Sheet phường đang ẩn': 'Sheet bị ẩn nên không lập biểu — bỏ ẩn nếu cần lập',
    'Đoạn con thiếu tên đường': 'Bổ sung tên đường cho đoạn con trong file nguồn (hiện lý trình đang ghi theo mã đoạn)',
    'Sheet phường không có tủ': 'Kiểm lại sheet: chưa có dòng tủ (mã PE + tên tủ) nên không lập sheet danh mục',
}
LOAI_TT = list(HUONG)
COT_DEM = set(MAP.values()) - {'G', 'AM', 'AN', 'AO'}          # cột đếm (phải số nguyên); G, AM–AO là chiều dài (m)


def _chu(n):
    s = ''
    while n: n, k = divmod(n - 1, 26); s = chr(65 + k) + s
    return s


def _tx(v): return unicodedata.normalize('NFC', str(v)).strip().lower() if isinstance(v, str) else ''


def bo_cuc(rows, ten='?'):
    """Nhận diện cột theo TIÊU ĐỀ (dòng 1–6) -> ánh xạ cột chuẩn (bố cục file Q10/Q11: B mã PE, C tuyến, D tủ, E địa chỉ,
    F lý trình, G chiều dài … AP năm lắp đặt) sang cột thật. Hỗ trợ file có thêm cột "Phường/Xã", file không có cột đèn "Khác"…"""
    hd = [list(r) for r in rows[:6]]
    g = lambda r, c: _tx(hd[r][c - 1]) if 0 <= r < len(hd) and 0 < c <= len(hd[r]) else ''
    hr = next((r for r in range(len(hd)) if any(_tx(v) == 'mã pe' for v in hd[r])), None)
    if hr is None: raise LoiDuLieu('Sheet %s: không thấy tiêu đề "Mã PE" ở 6 dòng đầu — không phải sheet Tách khối lượng theo tủ.' % ten)
    ncol = max(len(x) for x in hd)
    def tim(*kws, row=hr, bat_buoc=True):
        for c in range(1, ncol + 1):
            t = g(row, c)
            if any(t.startswith(k) for k in kws): return c
        if bat_buoc: raise LoiDuLieu('Sheet %s: không thấy cột "%s" ở dòng tiêu đề — cột nguồn đã đổi, cần rà lại.' % (ten, kws[0]))
        return None
    def chua(kw):
        for r in range(len(hd)):
            for c in range(1, ncol + 1):
                if kw in g(r, c): return c
        return None
    cd, tram, den, tru, can, cap = (tim('chiều dài'), tim('trạm'), tim('đèn'), tim('trụ'), tim('cần'), tim('cáp'))
    for c, kw, nhan in ((tram, 'tổng', 'Trạm'), (den, 'tổng', 'Đèn'), (tru, 'tổng', 'Trụ'), (can, 'tổng', 'Cần'), (cap, 'tổng', 'Cáp'),
                        (tru + 1, 'bê tông', 'Trụ bê tông'), (can + 6, 'đôi', 'Cần đôi'), (cap + 1, 'nguồn', 'Cáp nguồn')):
        if not g(hr + 1, c).startswith(kw):
            raise LoiDuLieu('Sheet %s: cột %s dòng %d phải là "%s" của nhóm %s (đang là %r) — bố cục cột lạ, cần rà lại.' % (ten, _chu(c), hr + 2, kw, nhan, hd[hr + 1][c - 1] if c <= len(hd[hr + 1]) else None))
    m = {'A': 1, 'B': tim('mã pe'), 'C': tim('tuyến đường', 'tên đường'), 'D': tim('tên tủ'), 'E': tim('địa chỉ'), 'F': tim('lý trình'), 'G': cd}
    for k, ch in enumerate('HIJ'): m[ch] = tram + k
    for k, ch in enumerate('KLMNOP'): m[ch] = den + k
    m['Q'] = den + 6 if g(hr + 1, den + 6).startswith('khác') else None
    for k, ch in enumerate(['R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z', 'AA', 'AB', 'AC']): m[ch] = tru + k
    for k, ch in enumerate(['AD', 'AE', 'AF', 'AG', 'AH', 'AI', 'AJ', 'AK', 'AL']): m[ch] = can + k
    for k, ch in enumerate(['AM', 'AN', 'AO']): m[ch] = cap + k
    m['AP'] = chua('lắp đặt'); m['AQ'] = chua('tiếp nhận')
    if m['AP'] is None: raise LoiDuLieu('Sheet %s: không thấy cột năm/ngày lắp đặt tủ ("Năm lắp đặt" hoặc "TĐK lắp đặt").' % ten)
    return m


class Luoi:
    """Lưới giá trị một sheet phường (đọc một lần), truy cập theo CỘT CHUẨN (bố cục Q10/Q11) và dòng; sv.L(cột) = chữ cột thật."""
    def __init__(self, ws, ten=None):
        self.rows = [list(r) for r in ws.iter_rows(values_only=True)]
        self.max_row = len(self.rows)
        self.ten = ten or getattr(ws, 'title', '?')
        self.m = bo_cuc(self.rows, self.ten)
        b6 = self.raw(self.m['B'], 6)
        self.dau = 6 if isinstance(b6, str) and b6.strip().upper().startswith('PE') else 7
        self.tong = self._tong()
        self.chi_nam = 'năm' in _tx(next((self.rows[r][self.m['AP'] - 1] for r in range(min(6, self.max_row)) if self.m['AP'] <= len(self.rows[r]) and _has(self.rows[r][self.m['AP'] - 1], 'lắp đặt')), ''))
    def raw(self, j, r):
        if j is None or r < 1 or r > self.max_row: return None
        row = self.rows[r - 1]
        return row[j - 1] if j <= len(row) else None
    def __call__(self, col, r):
        return self.raw(self.m[col] if col in self.m else col_idx(col), r)
    def L(self, col):
        j = self.m[col] if col in self.m else col_idx(col)
        return _chu(j) if j else None
    def _tong(self):
        """Dòng tổng phường: B = 'pe', hoặc A bắt đầu 'TỔNG', hoặc dòng cuối không mã/tuyến/tủ mà có số."""
        for r in range(self.dau, self.max_row + 1):
            a = self.raw(1, r)
            if self('B', r) == 'pe' or (isinstance(a, str) and a.strip().upper().startswith('TỔNG')): return r
        for r in range(self.max_row, self.dau - 1, -1):
            if all(self(c, r) in (None, '') for c in 'BCDEF'):
                if any(isinstance(self(c, r), (int, float)) and not isinstance(self(c, r), bool) for c in MAP.values()): return r
                continue
            break
        return None
    def het(self): return (self.tong - 1) if self.tong else self.max_row


_CI = {}
def col_idx(col):
    if col not in _CI:
        n = 0
        for ch in col: n = n * 26 + ord(ch) - 64
        _CI[col] = n
    return _CI[col]


def find_tus(sv):
    """Tủ = dòng có mã PE (cột B) và tên tủ; dòng B trống ngay dưới (có tuyến/tên đoạn/lý trình) là đoạn con. Trả (tủ, tủ thiếu tên, dòng mồ côi)."""
    tus, thieu_ten, mo_coi, cur = [], [], [], None
    co_so = lambda r: any(isinstance(sv(c, r), (int, float)) and not isinstance(sv(c, r), bool) and sv(c, r) != 0 for c in MAP.values())
    for r in range(sv.dau, sv.het() + 1):
        b = sv('B', r)
        if isinstance(b, str) and b.strip().upper().startswith('PE') and sv('D', r) not in (None, ''):
            cur = {'row': r, 'kids': []}; tus.append(cur)
        elif b not in (None, ''):
            if isinstance(b, str) and b.strip().upper().startswith('PE') and b.strip() != 'pe': thieu_ten.append(r)
            cur = None
        elif cur is not None and any(sv(c, r) not in (None, '') for c in 'CDF'): cur['kids'].append(r)
        elif cur is None and co_so(r): mo_coi.append(r)
    return tus, thieu_ten, mo_coi


def dem_tu_doc_lap(sv):
    """Đếm tủ theo cách khác (kiểm tiêu chí 1): mọi dòng cột B bắt đầu 'PE' trừ dòng tổng 'pe' viết thường."""
    return sum(1 for r in range(sv.dau, sv.het() + 1) if isinstance(sv('B', r), str) and sv('B', r).strip().upper().startswith('PE') and sv('B', r).strip() != 'pe')


def _doc_nguon(nguon):
    srcwb = _mo(nguon, 'file nguồn', read_only=True, data_only=True)
    if getattr(srcwb, 'epoch', None) and srcwb.epoch.year == 1904: raise LoiDuLieu('File nguồn dùng hệ ngày 1904 (Mac) — chưa hỗ trợ, lưu lại bằng Excel Windows.')
    return srcwb


def xem_nguon(nguon):
    """Đọc nhanh file nguồn: các sheet phường và số tủ (để hiện trước khi chạy)."""
    srcwb = _doc_nguon(nguon)
    sheets = sheet_phuong(srcwb)
    if not sheets: raise LoiDuLieu('File nguồn không có sheet phường (tên dạng "25.Tên phường") đang hiện.')
    out = [{'sheet': s, 'so_tu': len(find_tus(Luoi(srcwb[s], s))[0])} for s in sheets]
    srcwb.close(); return out


def _u16(s): return len(s.encode('utf-16-le')) // 2


def _ten_sheet(pp, i, ten_tu, used):
    t = unicodedata.normalize('NFC', '%s-%02d.%s' % (pp, i, ten_tu))
    t = re.sub(r'[\x00-\x1f\x7f]+', ' ', t)
    for ch in "[]:*?/\\'": t = t.replace(ch, '-')
    t = re.sub(r'\s+', ' ', t).strip()
    while _u16(t) > 31: t = t[:-1]
    t = t.rstrip() or ('%s-%02d' % (pp, i))
    goc, k = t, 2
    while t.lower() in used:                           # trùng (không phân biệt hoa/thường, kể cả sheet sẵn có của nguồn)
        hau = '~%d' % k; t = goc
        while _u16(t + hau) > 31: t = t[:-1]
        t = t.rstrip() + hau; k += 1
    used.add(t.lower()); return t


def nam_lap_dat(ap, chi_nam=False):
    """Năm từ ô "TĐK lắp đặt" — đúng như công thức Excel ghi vào biểu (cùng kết quả khi Excel tính lại). Trả (năm|'', ghi chú lỗi)."""
    if isinstance(ap, bool) or ap is None: return '', None
    if isinstance(ap, (datetime.datetime, datetime.date)):
        if not isinstance(ap, datetime.datetime): ap = datetime.datetime(ap.year, ap.month, ap.day)
        x = (ap - datetime.datetime(1899, 12, 30)).days
        if x > 3000: return ap.year, None
        return (x if x >= 1900 else ''), ('so', x)
    if isinstance(ap, (int, float)):
        x = ap
        if x > 3000:
            try: return (datetime.datetime(1899, 12, 30) + datetime.timedelta(days=int(x))).year, None
            except OverflowError: return '', None
        if x >= 1900: return (int(x) if x == int(x) else x), None
        return '', None
    if isinstance(ap, str):
        s = ap.strip()
        if re.fullmatch(r'\d{4}', s[-4:]):
            sai = None
            if re.fullmatch(r'\d{4}', s) and 1900 <= int(s) <= 2100: return int(s), None      # ghi thẳng số năm dạng chữ ("1994") là hợp lệ
            m = re.fullmatch(r'(\d{1,2})/(\d{1,2})/(\d{4})', s)
            try:
                if not m: raise ValueError
                datetime.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
            except ValueError: sai = ('dinh_dang', s)
            return int(s[-4:]), sai
    return '', None


CHUA_LT = '(chưa có lý trình)'
def vn(x):
    """Số kiểu Việt Nam trong câu chữ: 1.234,5"""
    if isinstance(x, bool) or not isinstance(x, (int, float)): return str(x)
    s = ('%.2f' % x).rstrip('0').rstrip('.') if x != int(x) else str(int(x))
    a, _, b = s.partition('.'); neg = a.startswith('-'); a = a.lstrip('-')
    a = '{:,}'.format(int(a)).replace(',', '.')
    return ('-' if neg else '') + a + (',' + b if b else '')


CT_NAM = ('IFERROR(IF(ISNUMBER({x}),IF({x}>3000,YEAR({x}),IF({x}>=1900,{x},"")),'
          'IF(SUMPRODUCT(--ISNUMBER(--MID(RIGHT(TRIM({x}),4),{{1,2,3,4}},1)))=4,VALUE(RIGHT(TRIM({x}),4)),"")),"")')


def dung(mau, nguon, co_gia=True, sheets=None, gioi_han=None, tien_do=None, nam_nay=None):
    """Dựng biểu từng tủ. Trả (built_bytes, meta). sheets: danh sách sheet phường (None = tất cả); gioi_han: thử N tủ đầu."""
    nam_nay = nam_nay or datetime.date.today().year
    srcwb = _doc_nguon(nguon)
    wb = _mo(mau, 'file mẫu')
    tat_ca = sheet_phuong(srcwb)
    if sheets:
        sai = [s for s in sheets if s not in tat_ca]
        if sai: raise LoiDuLieu('Không có sheet phường: %s' % ', '.join(sai))
    SHEETS, LUOI = kiem_bo_cuc(srcwb, wb, sheets or tat_ca)
    an = [w.title for w in srcwb.worksheets if w.sheet_state != 'visible' and re.match(r'\d+\.', w.title)]
    ten_nguon = [w.title for w in srcwb.worksheets]
    srcwb.close()
    ws0, wsp = wb['Danh muc tai san'], wb[PRICE]
    wsp._images = []
    pq = "'" + PRICE + "'!"
    cache, checks, names, alltus, bysheet = {}, [], [], [], {}
    used = set(x.lower() for x in ten_nguon) | {PRICE.lower()}
    def note(SHEET, title, ten, loai, nd, dong=None, huong=None):
        checks.append({'sheet': SHEET, 'title': title, 'ten': ten, 'loai': loai, 'nd': nd, 'dong': dong or '', 'huong': huong or HUONG.get(loai, '')})
    for s in an: note(s, '', '', 'Sheet phường đang ẩn', 'Sheet "%s" đang ẩn nên không lập biểu' % s)
    TIM = {s: find_tus(LUOI[s]) for s in SHEETS}
    tong = sum(len(TIM[s][0]) for s in SHEETS)
    if gioi_han: tong = min(tong, gioi_han)
    da, gia_thieu = 0, {}
    for SHEET in SHEETS:
        sv = LUOI[SHEET]; q = "'" + SHEET.replace("'", "''") + "'!"
        pp = SHEET.split('.')[0]
        tus, thieu_ten, mo_coi = TIM[SHEET]; bysheet[SHEET] = []
        for r in thieu_ten: note(SHEET, '', str(sv('B', r)), 'Tủ thiếu tên (không lập biểu)', 'Dòng %d có mã "%s" nhưng không có tên tủ (cột Tên tủ)' % (r, sv('B', r)), '%s!%d' % (SHEET, r))
        for r in mo_coi: note(SHEET, '', '', 'Dòng không thuộc tủ nào', 'Dòng %d có số liệu nhưng không nằm dưới tủ nào' % r, '%s!%d' % (SHEET, r))
        if gioi_han: tus = tus[:max(0, gioi_han - da)]
        for i, tu in enumerate(tus, 1):
            r = tu['row']; dong = '%s!%d' % (SHEET, r)
            ten_tu = str(sv('D', r)).strip()
            title = _ten_sheet(pp, i, ten_tu, used)
            ws = wb.copy_worksheet(ws0); ws.title = title
            if ws.title != title: raise LoiDuLieu('Không đặt được tên sheet "%s" (thành "%s")' % (title, ws.title))
            names.append(title); bysheet[SHEET].append(title)
            ws.sheet_view.tabSelected = False; ws.sheet_view.topLeftCell = 'A1'
            cv = cache.setdefault(title, {})
            def ghi(loai, nd, d=dong, title=title, ten_tu=ten_tu, huong=None): note(SHEET, title, ten_tu, loai, nd, d, huong)
            def setf(cell, formula, value, clear=True, ws=ws, cv=cv):
                ws[cell] = '=' + formula; cv[cell] = value
                if clear and ws[cell].fill.fill_type and ws[cell].fill.fgColor.rgb == YEL: ws[cell].fill = copy.copy(NOFILL)
            # --- dòng 10: thông tin tủ
            ws['A10'] = str(i)
            setf('B10', '"Tên tuyến đường: "&%s%s%d' % (q, sv.L('C'), r), 'Tên tuyến đường: %s' % (sv('C', r) or ''))
            for cc, sc in (('C', 'B'), ('D', 'D'), ('E', 'E')):
                vv = '' if sv(sc, r) is None else str(sv(sc, r))
                du = vv.strip() != '' and (cc != 'C' or re.match(r'PE\d{6,}', vv.strip().upper()))   # ô còn thiếu (trống, chỉ ghi "PE") giữ vàng
                setf('%s10' % cc, '%s%s%d&""' % (q, sv.L(sc), r), vv, clear=bool(du))
            # năm đầu tư / năm đưa vào sử dụng: chỉ lấy NĂM từ cột AP "TĐK lắp đặt"
            ap = sv('AP', r); x = '%s%s%d' % (q, sv.L('AP'), r)
            nam, loi = nam_lap_dat(ap, sv.chi_nam)
            if loi and loi[0] == 'so': ghi('Ngày lắp đặt gõ dạng số', 'Ô TĐK lắp đặt là số %d định dạng ngày, đã lấy năm %s' % (loi[1], nam))
            if loi and loi[0] == 'dinh_dang': ghi('Ngày lắp đặt sai định dạng', 'Ô TĐK lắp đặt ghi "%s", đã lấy năm %s' % (loi[1], nam))
            for c in 'IJ':
                setf('%s10' % c, CT_NAM.format(x=x), nam, clear=(nam != ''))
                ws['%s10' % c].alignment = Alignment(horizontal='center', vertical='center'); ws['%s10' % c].number_format = '0'
            if nam == '':
                aq = sv('AQ', r)
                if isinstance(ap, str) and ap.startswith('#'):
                    ghi('Thiếu năm', 'Cột TĐK lắp đặt báo %s' % ap.strip(), huong='Ô lấy ngày lắp đặt bằng công thức tra mã PE từ file liên kết ngoài: kiểm mã PE của tủ trong file đó (hoặc cập nhật liên kết) rồi chạy lại')
                else:
                    ghi('Thiếu năm', 'Chưa có ngày lắp đặt' + (' (tủ tiếp nhận %s)' % aq if aq else ''), huong='Bổ sung ngày lắp đặt theo hồ sơ tiếp nhận/hoàn công của tủ' if aq else None)
            elif nam < 1975 or nam > nam_nay: ghi('Năm lắp đặt bất thường', 'Năm lắp đặt %s (ô ghi %r)' % (nam, ap))
            if not re.match(r'PE\d{6,}', str(sv('B', r)).strip().upper()): ghi('Thiếu mã PE', 'Mã PE trong nguồn ghi: %s' % sv('B', r), huong='Bổ sung mã PE khi có quyết định/biên bản tiếp nhận tủ, rồi chạy lại')
            if sv('E', r) in (None, ''): ghi('Thiếu địa chỉ tủ', 'Ô địa chỉ tủ để trống')
            if sv('C', r) in (None, ''): ghi('Thiếu tên tuyến', 'Ô tên tuyến của dòng tủ để trống')
            kids = tu['kids']
            if not kids: ghi('Tủ không có đoạn tuyến', 'Không có đoạn tuyến con dưới dòng tủ; lý trình lấy từ dòng tủ')
            for k in kids:
                if sv('F', k) in (None, ''): ghi('Thiếu lý trình', 'Đoạn "%s" (dòng %d) chưa có lý trình' % (sv('C', k), k), '%s!%d' % (SHEET, k))
            same = all(str(sv('C', k)).strip() == str(sv('C', r)).strip() for k in kids)
            parts_f, parts_v = [], []
            for k in kids:
                fk = 'IF(%s%s%d&""="","%s",%s%s%d)' % (q, sv.L('F'), k, CHUA_LT, q, sv.L('F'), k); vk = str(sv('F', k)) if sv('F', k) not in (None, '') else CHUA_LT
                if same and len(kids) == 1: parts_f.append(fk); parts_v.append(vk)
                else:
                    kc = 'C' if sv('C', k) not in (None, '') else 'D'          # đoạn không ghi tên tuyến: lấy tên đoạn
                    if kc == 'D': ghi('Đoạn con thiếu tên đường', 'Đoạn "%s" (dòng %d) để trống tên đường, lý trình ghi theo mã đoạn' % (sv('D', k) or '', k), '%s!%d' % (SHEET, k))
                    if sv(kc, k) in (None, ''): parts_f.append(fk); parts_v.append(vk)       # không tên tuyến lẫn tên đoạn: chỉ lý trình
                    else: parts_f.append('%s%s%d&": "&%s' % (q, sv.L(kc), k, fk)); parts_v.append('%s: %s' % (sv(kc, k), vk))
            lt = '\n'.join(parts_v)
            setf('F10', '&CHAR(10)&'.join(parts_f) if parts_f else '%s%s%d&""' % (q, sv.L('F'), r), lt if parts_f else str(sv('F', r) or ''))
            for c in 'DEF':
                ws['%s10' % c].alignment = Alignment(horizontal='center' if c != 'F' else 'left', vertical='center', wrap_text=True)
            ws['C10'].alignment = Alignment(horizontal='center', vertical='center', shrink_to_fit=True)
            def lines(txt, w): return sum(max(1, math.ceil(len(s) / w)) for s in str(txt).split('\n'))
            n = max(lines(lt, 11), lines(sv('D', r), 13), lines(sv('E', r), 15), lines(cv['B10'], 32), 1)
            ws.row_dimensions[10].height = max(24, round(n * 12.8 + 6, 1))
            # --- cột H: số lượng/khối lượng
            for tr, col in MAP.items():
                v = sv(col, r)
                if isinstance(v, str) and v.strip() not in ('', '-', '–', '—'): ghi('Số lượng dạng chữ', 'Cột %s (%s) ghi "%s" — tính là 0' % (sv.L(col), ws0['B%d' % tr].value, v.strip()))
                if num(v) < 0: ghi('Số âm', 'Cột %s (%s) = %s' % (sv.L(col), ws0['B%d' % tr].value, vn(v)))
                if col in COT_DEM and num(v) != int(num(v)): ghi('Số lẻ ở cột đếm', 'Cột %s (%s) = %s' % (sv.L(col), ws0['B%d' % tr].value, vn(v)))
                if sv.L(col): setf('H%d' % tr, 'N(%s%s%d)' % (q, sv.L(col), r), num(v))
                else: ws['H%d' % tr] = 0; cv['H%d' % tr] = 0          # nguồn không có cột này (vd đèn "Khác")
                ws['H%d' % tr].number_format = '[$-42A]#,##0.0' if (tr in (11, 48, 49, 50) and num(v) != int(num(v))) else '[$-42A]#,##0'
            for tr, ch in SUMROWS.items():
                setf('H%d' % tr, '+'.join('H%d' % x for x in ch), sum(cv['H%d' % x] for x in ch)); ws['H%d' % tr].number_format = '[$-42A]#,##0'
            # --- cột L: nguyên giá ước tính, cột O: ghi chú nguồn giá
            for tr in (PRICED if co_gia else []):
                p = num(wsp['D%d' % tr].value)
                if cv['H%d' % tr] > 0 and not p: gia_thieu.setdefault(tr, []).append(title)
                setf('L%d' % tr, 'H%d*%s$D$%d' % (tr, pq, tr), cv['H%d' % tr] * p)
                gc = wsp['E%d' % tr].value or ''
                setf('O%d' % tr, 'IF(H%d>0,%s$E$%d,"")' % (tr, pq, tr), gc if cv['H%d' % tr] > 0 else '')
                ws['O%d' % tr].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                if cv['H%d' % tr] > 0 and (ws.row_dimensions[tr].height or 15) < 27: ws.row_dimensions[tr].height = 27
            for tr in ([23, 26, 30, 34, 39, 12, 15, 22, 38, 48, 51] if co_gia else []):
                setf('L%d' % tr, '+'.join('L%d' % x for x in LSUM[tr]), sum(cv.get('L%d' % x, 0) for x in LSUM[tr]))
            for tr in range(11, 52):
                ws['L%d' % tr].number_format = '[$-42A]#,##0;-#,##0;"-"'
                ws['L%d' % tr].alignment = Alignment(horizontal='right', vertical='center')
                ws['H%d' % tr].alignment = Alignment(horizontal='center', vertical='center')
            # --- đối chiếu: dòng tủ = tổng các đoạn con; tổng = tổng thành phần
            for col in sorted(set(MAP.values()) - {'H', 'I', 'J'}):
                if kids and abs(num(sv(col, r)) - sum(num(sv(col, k)) for k in kids)) > 1e-6:
                    ghi('Dòng tủ lệch tổng đoạn con', 'Cột %s: dòng tủ = %s, tổng đoạn con = %s' % (sv.L(col), vn(num(sv(col, r))), vn(round(sum(num(sv(col, k)) for k in kids), 2))))
            for tot, parts in ((12, [13, 14]), (15, [16, 17, 18, 19, 20, 21]), (22, [23, 26, 30, 34]), (38, [39, 44, 45, 46, 47]), (48, [49, 50])):
                s = sum(cv['H%d' % x] for x in parts)
                if abs(cv['H%d' % tot] - s) > 1e-6: ghi('Tổng lệch cộng thành phần', '%s: tổng = %s, cộng thành phần = %s' % (ws0['B%d' % tot].value, vn(cv['H%d' % tot]), vn(s)))
            alltus.append({'row': r, 'nam': nam, 'title': title, 'sheet': SHEET, 'dia_chi': sv('E', r), 'ten': ten_tu, 'pe': sv('B', r), 'duong': sv('C', r),
                           'L51': cv.get('L51', 0), 'H': [cv['H%d' % x] for x in (11, 12, 15, 22, 38, 48)], 'so_doan': len(kids),
                           'src': {col: num(sv(col, r)) for col in MAP.values()}})
            da += 1
            if tien_do and (da % 5 == 0 or da == tong): tien_do(da, tong, SHEET)
        if gioi_han and da >= gioi_han: break
    if not names: raise LoiDuLieu('Không tìm thấy tủ nào (dòng có mã PE ở cột B và tên tủ ở cột D) trong các sheet đã chọn.')
    for tr, ds in gia_thieu.items():
        note('', '(Bảng giá)', '', 'Đơn giá trống', 'Dòng %d "%s" có số lượng ở %d tủ nhưng đơn giá trống/0 → nguyên giá 0' % (tr, ws0['B%d' % tr].value, len(ds)))
    # trùng mã PE giữa các tủ (cả khác phường)
    pe = {}
    for t in alltus:
        k = str(t['pe'] or '').strip().upper()
        if re.match(r'PE\d{6,}', k): pe.setdefault(k, []).append(t)
    for k, ds in pe.items():
        if len(ds) > 1:
            for t in ds: note(t['sheet'], t['title'], t['ten'], 'Trùng mã PE', 'Mã %s trùng với: %s' % (k, ', '.join(x['title'] for x in ds if x is not t)), '%s!%d' % (t['sheet'], t['row']))
    wb.remove(ws0)
    if co_gia: wb.move_sheet(wsp, offset=len(wb.sheetnames))
    else: wb.remove(wsp)
    out = io.BytesIO(); wb.save(out)
    tonghop = []
    for SHEET in SHEETS:
        t = [x for x in alltus if x['sheet'] == SHEET]; sv = LUOI[SHEET]
        if not t and gioi_han: continue
        tot = [sum(x['H'][k] for x in t) for k in range(6)]
        pe_r = [sv.tong] if sv.tong else []
        src6 = [num(sv(c, pe_r[-1])) for c in ('G', 'H', 'K', 'R', 'AD', 'AM')] if pe_r else None
        so_doc_lap = dem_tu_doc_lap(sv)
        du = len(t) == len(TIM[SHEET][0])          # thử N tủ: không đối chiếu dòng tổng phường
        lech = []
        if pe_r and du:
            for col in sorted(set(MAP.values()), key=col_idx):          # đủ 35 cột; cột đếm phải khớp tuyệt đối
                a, b = sum(x['src'][col] for x in t), num(sv(col, pe_r[-1]))
                if abs(a - b) > (0.999 if col not in COT_DEM else 1e-6): lech.append({'cot': sv.L(col), 'tu': round(a, 2), 'nguon': b})
        ok = None if (not pe_r or not du) else not lech
        tonghop.append({'sheet': SHEET, 'so_tu': len(t), 'so_tu_doc_lap': so_doc_lap, 'tot': tot, 'src': src6, 'khop': ok, 'du': du, 'lech': lech,
                        'gia': sum(x['L51'] for x in t), 'thieu_nam': sum(1 for x in t if x['nam'] == '')})
    for x in alltus: x.pop('src', None)
    meta = {'quy_tac': 'v1.1 (skill v1.0 chốt 17/12/2026 + bổ sung Chốt 1)', 'bieu': names, 'co_gia': co_gia, 'names': names + ([PRICE] if co_gia else []), 'cache': cache, 'checks': checks,
            'tus': alltus, 'bysheet': {k: v for k, v in bysheet.items() if v}, 'tonghop': tonghop}
    return out.getvalue(), meta


# ------------------------------------------------------------------ chèn vào bản sao file nguồn (mức XML, không lxml)
def _khoi(xml, tag):
    """Trả (start_open, end_open, start_close, end_close) của khối <tag ...>...</tag>; khối tự đóng -> close=None."""
    m = re.search(r'<%s(\s[^>]*)?(/?)>' % tag, xml)
    if not m: return None
    if m.group(2) == '/': return (m.start(), m.end(), None, None)
    e = xml.index('</%s>' % tag, m.end())
    return (m.start(), m.end(), e, e + len('</%s>' % tag))


def _chen_khoi(xml, tag, con, child):
    """Nối các phần tử con (chuỗi) vào cuối khối <tag>, cập nhật count; trả (xml, số con trước khi nối)."""
    k = _khoi(xml, tag)
    if k is None: raise LoiDuLieu('styles.xml của file nguồn thiếu <%s>' % tag)
    s0, e0, s1, e1 = k
    mo = xml[s0:e0]
    if s1 is None:
        cu, mo = 0, mo[:-2].rstrip() + '>'
        than = ''
    else:
        than = xml[e0:s1]; cu = len(re.findall(r'<%s[\s/>]' % child, than))
    moi = len(con) + cu
    mo = re.sub(r'\s+x14ac:knownFonts="[^"]*"', '', mo)
    mo = re.sub(r'count="\d+"', 'count="%d"' % moi, mo) if 'count="' in mo else mo.replace('<%s' % tag, '<%s count="%d"' % (tag, moi), 1)
    return xml[:s0] + mo + than + ''.join(con) + '</%s>' % tag + xml[(e1 if s1 is not None else e0):], cu


def _str(e):
    s = ET.tostring(e, encoding='unicode')
    return s.replace(' xmlns="%s"' % NS, '').replace(' xmlns:r="%s"' % RNS, '')


def _p(t): return t.lstrip('/') if t.startswith('/') else 'xl/' + t
_esc = lambda s: s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;').replace('"', '&quot;')


def chen(built, nguon, meta):
    """Chèn các sheet đã dựng vào BẢN SAO file nguồn; chỉ 4 phần khung của file nguồn thay đổi."""
    zb, zs = zipfile.ZipFile(io.BytesIO(built)), zipfile.ZipFile(io.BytesIO(nguon))
    src = {n: zs.read(n) for n in zs.namelist()}
    order = zs.namelist()
    bwb = ET.fromstring(zb.read('xl/workbook.xml'))
    brels = {r.get('Id'): r.get('Target') for r in ET.fromstring(zb.read('xl/_rels/workbook.xml.rels'))}
    bsheets = {s.get('name'): _p(brels[s.get('{%s}id' % RNS)]) for s in bwb.find(N + 'sheets')}
    sst = [''.join(t.text or '' for t in si.iter(N + 't')) for si in ET.fromstring(zb.read('xl/sharedStrings.xml'))] if 'xl/sharedStrings.xml' in zb.namelist() else []
    # --- gộp style: nối font/fill/border/numFmt/cellXfs của mẫu vào cuối styles.xml của nguồn (sửa chuỗi)
    st = src['xl/styles.xml'].decode('utf-8'); bst = ET.fromstring(zb.read('xl/styles.xml'))
    if re.search(r'<\w+:(styleSheet|fonts|cellXfs)\b', st): raise LoiDuLieu('styles.xml của file nguồn dùng tiền tố namespace — chưa hỗ trợ; mở và lưu lại file bằng Excel rồi thử lại.')
    off = {}
    for tag, child in (('fonts', 'font'), ('fills', 'fill'), ('borders', 'border')):
        st, off[tag] = _chen_khoi(st, tag, [_str(e) for e in bst.find(N + tag)], child)
    k = _khoi(st, 'numFmts')
    used = [int(x) for x in re.findall(r'numFmtId="(\d+)"', st[k[0]:(k[3] or k[1])])] if k else []
    nxt, nfmap = max(used + [163]) + 1, {}
    bnf = bst.find(N + 'numFmts')
    if bnf is not None and len(bnf):
        con = []
        for e in bnf:
            nfmap[e.get('numFmtId')] = str(nxt); e.set('numFmtId', str(nxt)); con.append(_str(e)); nxt += 1
        if k is None:
            m = re.search(r'<styleSheet\b[^>]*>', st); st = st[:m.end()] + '<numFmts count="0"/>' + st[m.end():]
        st, _ = _chen_khoi(st, 'numFmts', con, 'numFmt')
    kx = _khoi(st, 'cellXfs'); xoff = len(re.findall(r'<xf[\s/>]', st[kx[1]:kx[2]]))
    con = []
    for e in bst.find(N + 'cellXfs'):
        e.set('fontId', str(int(e.get('fontId', 0)) + off['fonts'])); e.set('fillId', str(int(e.get('fillId', 0)) + off['fills']))
        e.set('borderId', str(int(e.get('borderId', 0)) + off['borders'])); e.set('xfId', '0')
        if e.get('numFmtId') in nfmap: e.set('numFmtId', nfmap[e.get('numFmtId')])
        for a in ('applyFont', 'applyFill', 'applyBorder', 'applyNumberFormat'): e.set(a, '1')
        con.append(_str(e))
    st, _ = _chen_khoi(st, 'cellXfs', con, 'xf')
    src['xl/styles.xml'] = st.encode('utf-8')

    def conv(name):
        root = ET.fromstring(zb.read(bsheets[name]))
        cv = meta['cache'].get(name, {})
        for col in root.iter(N + 'col'):
            if col.get('style'): col.set('style', str(int(col.get('style')) + xoff))
        for row in root.iter(N + 'row'):
            if row.get('s'): row.set('s', str(int(row.get('s')) + xoff))
        for c in root.iter(N + 'c'):
            c.set('s', str(int(c.get('s', 0)) + xoff))
            f, v = c.find(N + 'f'), c.find(N + 'v')
            if f is not None:
                if v is None: v = ET.SubElement(c, N + 'v')
                if c.get('r') not in cv: raise LoiDuLieu('Sheet "%s": ô %s có công thức nhưng chưa tính được giá trị — file mẫu có công thức lạ ngoài các khối, kiểm lại file mẫu.' % (name, c.get('r')))
                val = cv[c.get('r')]
                if isinstance(val, str): c.set('t', 'str'); v.text = val
                else:
                    c.attrib.pop('t', None); v.text = repr(float(val)) if val != int(val) else str(int(val))
            elif c.get('t') == 's':
                txt = sst[int(v.text)]; c.remove(v); c.set('t', 'inlineStr')
                t = ET.SubElement(ET.SubElement(c, N + 'is'), N + 't'); t.text = txt
                t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        for tag in ('drawing', 'legacyDrawing'):
            for d in root.findall(N + tag): root.remove(d)
        for svw in root.iter(N + 'sheetView'): svw.attrib.pop('tabSelected', None)
        return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ET.tostring(root, encoding='utf-8', xml_declaration=False)

    wbx = src['xl/workbook.xml'].decode('utf-8'); rel = src['xl/_rels/workbook.xml.rels'].decode('utf-8'); ct = src['[Content_Types].xml'].decode('utf-8')
    m = re.search(r'xmlns:(\w+)="%s"' % re.escape(RNS), wbx)
    if not m: raise LoiDuLieu('workbook.xml của file nguồn không khai báo namespace quan hệ — file lạ, mở và lưu lại bằng Excel.')
    rp = m.group(1)
    goc_wb = re.search(r'<(\w+:)?workbook\b[^>]*>', wbx).group(0)
    khai = '' if ('xmlns:%s=' % rp) in goc_wb else ' xmlns:%s="%s"' % (rp, RNS)     # openpyxl khai namespace ngay trên từng <sheet>
    existing = set(html.unescape(x).lower() for x in re.findall(r'<sheet\s[^>]*name="([^"]*)"', wbx))
    sid = max([int(x) for x in re.findall(r'<sheet\s[^>]*sheetId="(\d+)"', wbx)] + [0])
    ids = set(re.findall(r'Id="([^"]+)"', rel)); rid = 0
    def rid_moi():
        nonlocal rid
        rid += 1
        while 'rIdD%d' % rid in ids: rid += 1
        return 'rIdD%d' % rid
    fno = 0
    nsheets_before = len(re.findall(r'<sheet\s', wbx))
    add_s, add_r, add_c, newparts = '', '', '', []
    for name in meta['names']:
        if name.lower() in existing: raise LoiDuLieu('File nguồn đã có sheet trùng tên "%s" (có thể đã chèn từ lần chạy trước) — chọn lại file nguồn gốc.' % name)
        sid += 1; fno += 1; r_id = rid_moi()
        part = 'xl/worksheets/dmts%d.xml' % fno
        while part in src: fno += 1; part = 'xl/worksheets/dmts%d.xml' % fno
        src[part] = conv(name); newparts.append(part)
        add_s += '<sheet%s name="%s" sheetId="%d" %s:id="%s"/>' % (khai, _esc(name), sid, rp, r_id)
        add_r += '<Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/dmts%d.xml"/>' % (r_id, fno)
        add_c += '<Override PartName="/%s" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' % part
    # lặp 2 dòng tiêu đề bảng (8:9) ở mỗi trang in của các biểu
    def _dn(i, nm):
        qn = "'" + nm.replace("'", "''") + "'!"
        cfg = meta.get('in', {}).get(nm)
        if not cfg: return '<definedName name="_xlnm.Print_Titles" localSheetId="%d">%s</definedName>' % (nsheets_before + i, _esc(qn + '$8:$9'))
        vung = re.sub(r'([A-Z]+)(\d+)', r'$\1$\2', cfg['vung'])
        x = '<definedName name="_xlnm.Print_Area" localSheetId="%d">%s</definedName>' % (nsheets_before + i, _esc(qn + vung))
        if cfg.get('tieu_de'):
            x += '<definedName name="_xlnm.Print_Titles" localSheetId="%d">%s</definedName>' % (nsheets_before + i, _esc(qn + cfg['tieu_de']))
        return x
    dn = ''.join(_dn(i, nm) for i, nm in enumerate(meta['bieu']))
    wbx = wbx.replace('</sheets>', add_s + '</sheets>', 1)
    if '</definedNames>' in wbx: wbx = wbx.replace('</definedNames>', dn + '</definedNames>', 1)
    elif re.search(r'<definedNames\s*/>', wbx): wbx = re.sub(r'<definedNames\s*/>', '<definedNames>' + dn + '</definedNames>', wbx, count=1)
    else: wbx = wbx.replace('</sheets>', '</sheets><definedNames>' + dn + '</definedNames>', 1)
    src['xl/workbook.xml'] = wbx.encode('utf-8')
    src['xl/_rels/workbook.xml.rels'] = rel.replace('</Relationships>', add_r + '</Relationships>', 1).encode('utf-8')
    src['[Content_Types].xml'] = ct.replace('</Types>', add_c + '</Types>', 1).encode('utf-8')
    out = io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
        for n in order + newparts: zo.writestr(n, src[n])
    return out.getvalue()


# ------------------------------------------------------------------ workbook CHỈ GIÁ TRỊ cho PDF (xuat_pdf không tính công thức chéo file)
def bang_in(built, meta):
    """Workbook gồm mọi biểu, công thức thay bằng giá trị đã tính (công thức trỏ sang sheet phường không có ở đây), lặp dòng 8:9."""
    wb = openpyxl.load_workbook(io.BytesIO(built))
    giu = set(meta['bieu'])
    for ws in list(wb.worksheets):
        if ws.title not in giu: wb.remove(ws); continue
        for ref, v in meta['cache'].get(ws.title, {}).items():
            ws[ref].value = v if v != '' else None
        ws.print_title_rows = '8:9'
        ws.row_dimensions[10].height = None          # dòng thông tin tủ: để bộ vẽ PDF tự đo chiều cao theo font thật (lý trình nhiều đoạn)
    return wb


def chi_hien(wb, meta, sheet):
    """Chỉ để hiện các biểu của một phường (bộ vẽ PDF in các sheet đang hiện)."""
    hien = set(meta['bysheet'][sheet])
    for ws in wb.worksheets: ws.sheet_state = 'visible' if ws.title in hien else 'hidden'
    return wb


def kiem_pdf(pdf_bytes, so_bieu):
    """Đếm trong PDF: số "TỔNG CỘNG" = số biểu, trang nào cũng có tiêu đề bảng, không ô lỗi."""
    import pdfplumber
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pp:
        tx = [p.extract_text() or '' for p in pp.pages]
    tc = sum(x.count('TỔNG CỘNG') for x in tx); td = sum('Tên tài sản' in x for x in tx)
    loi = sum(len(re.findall(r'#REF|#NAME|#VALUE|#N/A|#DIV|Err:', x)) for x in tx)
    return {'trang': len(tx), 'tong_cong': tc, 'tieu_de': td, 'o_loi': loi, 'dat': tc == so_bieu and td == len(tx) and loi == 0}


# ------------------------------------------------------------------ Báo cáo kết quả thực hiện
def bao_cao(meta, ten_nguon, ngay=None):
    F = lambda b=False, sz=11, i=False: Font(name='Times New Roman', size=sz, bold=b, italic=i)
    thin = Side(style='thin'); BD = Border(left=thin, right=thin, top=thin, bottom=thin)
    HD = PatternFill('solid', fgColor='E8EEF5'); WARN = PatternFill('solid', fgColor='FFF2CC')
    NUM, NUM1 = '[$-42A]#,##0', '[$-42A]#,##0.0'
    ds_sheet = [t['sheet'] for t in meta['tonghop']]
    def phuong(s): return ten_phuong(s, ds_sheet)
    def table(ws, r0, heads, rows, widths, fmts=None, total=None):
        for j, h in enumerate(heads, 1):
            c = ws.cell(r0, j, h); c.font = F(True, 10); c.fill = HD; c.border = BD
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            ws.column_dimensions[CL(j)].width = widths[j - 1]
        ws.row_dimensions[r0].height = 42
        for i, row in enumerate(rows + ([total] if total else []), 1):
            last = total is not None and i == len(rows) + 1
            for j, v in enumerate(row, 1):
                c = ws.cell(r0 + i, j, v); c.font = F(last, 10); c.border = BD
                c.alignment = Alignment(horizontal='left' if isinstance(v, str) and heads[j - 1] not in ('Đối chiếu dòng tổng nguồn',) and v != 'TỔNG CỘNG' else 'center', vertical='center', wrap_text=True)
                if isinstance(v, (int, float)) and fmts and fmts[j - 1]: c.number_format = fmts[j - 1]; c.alignment = Alignment(horizontal='right', vertical='center')
                if last: c.fill = HD
        ws.print_title_rows = '%d:%d' % (r0, r0)
        return r0 + len(rows) + (1 if total else 0)
    def setup(ws, title, sub, ncol):
        ws['A1'] = title; ws['A1'].font = F(True, 13); ws['A2'] = sub; ws['A2'].font = F(False, 10, True)
        for r in (1, 2):
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol); ws.cell(r, 1).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.row_dimensions[1].height = 24; ws.row_dimensions[2].height = 30
        ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = 9; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
        ws.page_margins.left = ws.page_margins.right = 0.4; ws.page_margins.top = ws.page_margins.bottom = 0.5
    ngay = ngay or datetime.date.today()
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = 'Tổng hợp'
    ntu = len(meta['tus'])
    setup(ws, 'BÁO CÁO KẾT QUẢ THỰC HIỆN LẬP DANH MỤC TÀI SẢN CHIẾU SÁNG ĐÔ THỊ THEO TỦ ĐIỀU KHIỂN',
          'Nguồn số liệu: %s · Lập ngày %s · %d tủ / %d phường · Quy tắc điền %s' % (ten_nguon, ngay.strftime('%d/%m/%Y'), ntu, len(meta['tonghop']), meta.get('quy_tac', '')), 12)
    heads = ['STT', 'Phường', 'Số tủ (biểu)', 'Chiều dài tuyến (m)', 'Trạm đèn', 'Bộ đèn', 'Trụ', 'Cần', 'Cáp nguồn (m)', 'Nguyên giá ước tính (đồng)', 'Số tủ thiếu năm', 'Đối chiếu dòng tổng nguồn']
    dc = lambda t: 'Chưa đủ tủ (chạy thử)' if not t.get('du', True) else {True: 'Khớp', False: 'LỆCH', None: 'Không có dòng tổng'}[t['khop']]
    cg = meta.get('co_gia', True)
    rows = [[i, phuong(t['sheet']), t['so_tu'], *t['tot'], t['gia'] if cg else 'không điền', t['thieu_nam'], dc(t)] for i, t in enumerate(meta['tonghop'], 1)]
    tot = ['', 'TỔNG CỘNG', sum(r[2] for r in rows), *[(sum(r[k] for r in rows) if cg or k != 9 else 'không điền') for k in range(3, 11)], 'Khớp' if all(t['khop'] for t in meta['tonghop']) else 'Có phường lệch / chưa đối chiếu']
    end = table(ws, 4, heads, rows, [5, 22, 9, 13, 9, 9, 9, 9, 13, 20, 9, 16], [None, None, NUM, NUM1, NUM, NUM, NUM, NUM, NUM1, NUM, NUM, None], tot)
    loai = {}
    for c in meta['checks']: loai[c['loai']] = loai.get(c['loai'], 0) + 1
    co_tt = len({c['title'] for c in meta['checks'] if c['title'] not in ('', '(Bảng giá)')})
    ws.cell(end + 2, 1, 'Tồn tại cần xử lý: %d mục, %d tủ có tồn tại (chi tiết ở sheet "Tồn tại"):' % (len(meta['checks']), co_tt)).font = F(True, 10)
    for k, (l, n) in enumerate(sorted(loai.items(), key=lambda x: -x[1]), 1): ws.cell(end + 2 + k, 1, '- %s: %d trường hợp' % (l, n)).font = F(False, 10)
    if not loai: ws.cell(end + 3, 1, '- Không có').font = F(False, 10)
    ws2 = wb.create_sheet('Danh sách tủ')
    setup(ws2, 'DANH SÁCH TỦ ĐIỀU KHIỂN ĐÃ LẬP BIỂU', 'Mỗi dòng là một biểu danh mục tài sản; ô tô vàng là tủ còn tồn tại', 15)
    issue = {}
    for c in meta['checks']: issue.setdefault(c['title'], []).append(c['loai'])
    heads = ['STT', 'Phường', 'Sheet biểu', 'Mã PE', 'Tên tủ điều khiển', 'Địa chỉ tủ', 'Năm đầu tư / sử dụng', 'Chiều dài (m)', 'Trạm', 'Bộ đèn', 'Trụ', 'Cần', 'Cáp (m)', 'Nguyên giá ước tính (đồng)', 'Tồn tại']
    rows = [[i, phuong(t['sheet']), t['title'], t['pe'] or '', t['ten'], t['dia_chi'] or '', t['nam'], *t['H'], t['L51'] if cg else '', '; '.join(dict.fromkeys(issue.get(t['title'], [])))] for i, t in enumerate(meta['tus'], 1)]
    table(ws2, 4, heads, rows, [5, 16, 26, 15, 26, 26, 9, 10, 6, 8, 6, 6, 10, 16, 30], [None, None, None, None, None, None, '0', NUM1, NUM, NUM, NUM, NUM, NUM1, NUM, None])
    for i, r in enumerate(rows, 1):
        if r[-1]:
            for j in range(1, 16): ws2.cell(4 + i, j).fill = WARN
    ws2.freeze_panes = 'A5'
    ws3 = wb.create_sheet('Tồn tại')
    setup(ws3, 'CÁC TỒN TẠI CẦN XỬ LÝ', 'Biểu vẫn lập theo đúng số liệu nguồn; các mục dưới đây cần bổ sung hoặc rà lại trong file nguồn', 8)
    cs = sorted(meta['checks'], key=lambda c: (LOAI_TT.index(c['loai']) if c['loai'] in LOAI_TT else 99, c['title']))
    table(ws3, 4, ['STT', 'Loại tồn tại', 'Phường', 'Sheet biểu', 'Tên tủ điều khiển', 'Nội dung', 'Dòng nguồn', 'Hướng xử lý'],
          [[i, c['loai'], phuong(c['sheet']), c['title'], c['ten'], c['nd'], c.get('dong', ''), c.get('huong', '')] for i, c in enumerate(cs, 1)] or [['', 'Không có', '', '', '', '', '', '']],
          [5, 20, 15, 24, 22, 40, 20, 34])
    return wb


def _tat(s):
    return ''.join(w[0] for w in unicodedata.normalize('NFC', s).split() if w).upper()


def ten_phuong(sheet, ds=()):
    """Tên phường chuẩn từ tên sheet: "59.Cầu Kiệu(PN)" -> "Cầu Kiệu"; "23.Công viên Gia Định (P.ĐN)" -> "Đức Nhuận (Công viên Gia Định)"
    khi "ĐN" là chữ đầu tên một sheet phường khác."""
    m = re.search(r'\s*\(([^()]*)\)\s*$', sheet)
    goc = re.sub(r'^\d+\.\s*', '', sheet[:m.start()] if m else sheet).strip()
    hau = m.group(1).strip() if m else ''
    mp = re.match(r'(?i)(?:p\.|phường\s*)(.+)$', hau)
    if mp:
        viet = unicodedata.normalize('NFC', mp.group(1)).replace(' ', '').upper()
        for o in ds:
            if o == sheet: continue
            ten = ten_phuong(o)
            if _tat(ten) == viet or ten.upper() == viet: return '%s (%s)' % (ten, goc)
        return '%s (%s)' % (hau, goc)
    return goc


def tieu_chi(nguon, ketqua, meta):
    """Đối chiếu tiêu chí (chạy trong trình duyệt): trả danh sách (tên, đạt, ghi chú)."""
    za, zb = zipfile.ZipFile(io.BytesIO(nguon)), zipfile.ZipFile(io.BytesIO(ketqua))
    doi = [n for n in za.namelist() if za.read(n) != zb.read(n)]
    th = meta['tonghop']; du = [t for t in th if t.get('du', True)]
    doc_lap = sum(t['so_tu_doc_lap'] for t in du)
    so_bieu_du = sum(t['so_tu'] for t in du)
    kq = [('Không đụng sheet/link của file nguồn', set(doi) <= {'[Content_Types].xml', 'xl/_rels/workbook.xml.rels', 'xl/workbook.xml', 'xl/styles.xml'}, '%d phần khung thay đổi' % len(doi))]
    thieu = [t['sheet'] for t in du if t['so_tu'] != t['so_tu_doc_lap']]
    so = ('%d tủ trong %d sheet phường' % (sum(t['so_tu'] for t in th), len(meta['bieu']))) if meta.get('kieu') == 'phuong' else '%d biểu' % len(meta['bieu'])
    kq.append(('Đủ tủ, mỗi tủ một biểu' if meta.get('kieu') != 'phuong' else 'Đủ tủ, mỗi tủ một khối trong sheet phường', len(meta['bieu']) == len(set(meta['bieu'])) and not thieu,
               so + ('' if not du else ' / đếm độc lập %d' % doc_lap) + (' — thiếu ở ' + ', '.join(thieu) if thieu else '')))
    if du:
        lech = ['%s (cột %s)' % (t['sheet'], ', '.join(x['cot'] for x in t['lech'][:6])) for t in du if t['khop'] is False]
        kq.append(('Tổng 35 cột theo tủ khớp dòng tổng từng phường', not lech, '; '.join(lech) if lech else 'khớp %d phường' % len(du)))
    trung = sorted(set(c['nd'].split(' trùng')[0] for c in meta['checks'] if c['loai'] == 'Trùng mã PE'))
    kq.append(('Không trùng mã PE', not trung, ', '.join(trung) if trung else ''))
    mo = sum(1 for c in meta['checks'] if c['loai'] in ('Dòng không thuộc tủ nào', 'Tủ thiếu tên (không lập biểu)'))
    kq.append(('Không bỏ sót dòng số liệu', not mo, '%d dòng chưa thuộc biểu nào' % mo if mo else ''))
    return kq


# ================================================================== KIỂU 2: MỖI PHƯỜNG 1 SHEET (mẫu chốt "…A4 ngang-mẫu chốt")
# Mẫu: 1 sheet, dòng 1–4 tiêu đề; mỗi tủ một KHỐI (dòng "Tên tuyến đường" + 40 dòng tài sản + "TỔNG CỘNG" + dòng trống);
# cuối sheet là ghi chú hướng dẫn + "NGƯỜI LẬP BIỂU". Cột H số lượng (công thức link sheet phường nguồn), cột S đơn giá, T = H×S.
from openpyxl.formula.translate import Translator


def _la_bieu_phuong(ws):
    """Sheet biểu mẫu chốt: có dòng tiêu đề bảng STT / Tên tài sản (20 dòng đầu)."""
    return next((r for r in range(1, min(ws.max_row, 30) + 1) if _has(ws.cell(r, 1).value, 'STT') and _has(ws.cell(r, 2).value, 'Tên tài sản')), None)


def mau_phuong(wb):
    """Nhận diện mẫu chốt (mỗi phường 1 sheet). File mẫu có thể là cả workbook kết quả lần trước (sheet nguồn + sheet biểu):
    lấy SHEET BIỂU ĐẦU TIÊN làm mẫu. Ô "Tên tuyến đường" có thể là chữ hoặc công thức. Trả dict bố cục hoặc None."""
    for ws in wb.worksheets:
        if ws.sheet_state != 'visible' or not _la_bieu_phuong(ws): continue
        B = lambda r: ws.cell(r, 2).value
        dau = [r for r in range(1, ws.max_row + 1) if _has(B(r), 'Tên tuyến đường')]
        if not dau: continue
        r0 = dau[0]
        rt = next((r for r in range(r0 + 1, min(ws.max_row, r0 + 80) + 1) if _has(B(r), 'TỔNG CỘNG')), None)
        if rt is None or rt - r0 - 1 != 40: continue
        if not (_has(B(r0 + 1), 'chiều dài') and _has(B(rt - 1), 'ngầm')): continue
        L = (dau[1] - r0) if len(dau) > 1 else (rt - r0 + 3)
        # chân sheet: sau dòng TỔNG CỘNG cuối cùng
        cuoi = max(r for r in range(r0, ws.max_row + 1) if _has(B(r), 'TỔNG CỘNG'))
        co_chu = lambda r: any(ws.cell(r, c).value not in (None, '') and not (isinstance(ws.cell(r, c).value, str) and ws.cell(r, c).value.startswith('='))
                               for c in range(1, 20))
        chan = [r for r in range(cuoi + 1, ws.max_row + 1) if co_chu(r)]
        chan = [r for r in range(chan[0], ws.max_row + 1) if any(c.value not in (None, '') for c in ws[r])] if chan else []
        return {'ws': ws, 'r0': r0, 'rt': rt, 'L': L, 'chan': (chan[0], chan[-1]) if chan else None, 'cuoi': cuoi}
    return None


def kieu_mau(mau):
    """'tu' = mẫu cũ (mỗi tủ 1 sheet, có Bảng giá); 'phuong' = mẫu chốt mỗi phường 1 sheet."""
    wb = _mo(mau, 'file mẫu')
    if 'Danh muc tai san' in wb.sheetnames:
        kiem_mau(mau); return 'tu'
    if mau_phuong(wb): return 'phuong'
    raise LoiDuLieu('File mẫu không đúng bố cục đã biết: cần sheet "Danh muc tai san" (mỗi tủ 1 sheet) hoặc sheet có các khối '
                    '"Tên tuyến đường" + 40 dòng tài sản + "TỔNG CỘNG" (mỗi phường 1 sheet).')


def _ten_sheet_phuong(SHEET, used):
    m = re.search(r'\s*\(([^()]*)\)\s*$', SHEET)
    hau = m.group(1).strip() if m else ''
    goc_ = SHEET[:m.start()].strip() if m else SHEET
    # hậu tố là phường (vd "(P.ĐN)") thì giữ lại cho biết tài sản thuộc phường nào; hậu tố quận (vd "(PN)", "(Q10)") thì bỏ
    t = unicodedata.normalize('NFC', (goc_ + ' - ' + hau) if re.match(r'(?i)(p\.|phường|x\.|xã)', hau) else goc_) or SHEET
    for ch in "[]:*?/\\'": t = t.replace(ch, '-')
    while _u16(t) > 31: t = t[:-1]
    goc, k = t, 2
    while t.lower() in used:
        hau = '~%d' % k; t = goc
        while _u16(t + hau) > 31: t = t[:-1]
        t = t.rstrip() + hau; k += 1
    used.add(t.lower()); return t


_RE_HS = re.compile(r'^=\+?H(\d+)\*S(\d+)$')
_RE_SUM = re.compile(r'^=SUM\(([A-Z]+)(\d+):\1(\d+)\)$')


def dung_phuong(mau, nguon, sheets=None, gioi_han=None, tien_do=None, nam_nay=None, co_gia=True):
    """Dựng mỗi phường 1 sheet theo mẫu chốt. Trả (built_bytes, meta) — cùng dạng meta với dung() để chen()/bao_cao() dùng lại."""
    nam_nay = nam_nay or datetime.date.today().year
    srcwb = _doc_nguon(nguon)
    wb = _mo(mau, 'file mẫu')
    M = mau_phuong(wb)
    if not M: raise LoiDuLieu('File mẫu không phải mẫu "mỗi phường 1 sheet" (khối Tên tuyến đường + 40 dòng + TỔNG CỘNG).')
    tat_ca = sheet_phuong(srcwb)
    if sheets:
        sai = [s for s in sheets if s not in tat_ca]
        if sai: raise LoiDuLieu('Không có sheet phường: %s' % ', '.join(sai))
    SHEETS, LUOI = kiem_bo_cuc(srcwb, None, sheets or tat_ca)
    an = [w.title for w in srcwb.worksheets if w.sheet_state != 'visible' and re.match(r'\d+\.', w.title)]
    ten_nguon = [w.title for w in srcwb.worksheets]
    srcwb.close()
    wt, r0, rt, BL = M['ws'], M['r0'], M['rt'], M['L']
    for w in list(wb.worksheets):
        if w is not wt: wb.remove(w)
    nhan = {k: wt.cell(r0 + k, 2).value for k in range(1, 41)}            # k = 1..40  <->  dòng mẫu cũ 10+k
    NHAN = lambda tr: nhan.get(tr - 10, '')
    wt.title = '__mau_chot__'
    used = set(x.lower() for x in ten_nguon)
    cache, checks, names, alltus, bysheet = {}, [], [], [], {}
    def note(SHEET, title, ten, loai, nd, dong=None, huong=None):
        checks.append({'sheet': SHEET, 'title': title, 'ten': ten, 'loai': loai, 'nd': nd, 'dong': dong or '', 'huong': huong or HUONG.get(loai, '')})
    for s in an: note(s, '', '', 'Sheet phường đang ẩn', 'Sheet "%s" đang ẩn nên không lập biểu' % s)
    TIM = {s: find_tus(LUOI[s]) for s in SHEETS}
    tong = sum(len(TIM[s][0]) for s in SHEETS)
    if gioi_han: tong = min(tong, gioi_han)
    da = 0
    ncol = max(wt.max_column, 20)
    def chep_dong(ws, src_r, dst_r):
        for c in range(1, ncol + 1):
            o = wt.cell(src_r, c)
            if o.has_style or o.value is not None:
                n = ws.cell(dst_r, c); n._style = copy.copy(o._style)
                v = o.value
                if isinstance(v, str) and v.startswith('=') and src_r != dst_r:
                    v = Translator(v, origin=o.coordinate).translate_formula('%s%d' % (CL(c), dst_r))
                n.value = v
        h = wt.row_dimensions[src_r].height
        if h is not None: ws.row_dimensions[dst_r].height = h
    def chep_gop(ws, a, b, lech):
        for m in wt.merged_cells.ranges:
            if a <= m.min_row and m.max_row <= b:
                ws.merge_cells(start_row=m.min_row + lech, end_row=m.max_row + lech, start_column=m.min_col, end_column=m.max_col)
    for SHEET in SHEETS:
        sv = LUOI[SHEET]; q = "'" + SHEET.replace("'", "''") + "'!"
        tus, thieu_ten, mo_coi = TIM[SHEET]
        for r in thieu_ten: note(SHEET, '', str(sv('B', r)), 'Tủ thiếu tên (không lập biểu)', 'Dòng %d có mã "%s" nhưng không có tên tủ' % (r, sv('B', r)), '%s!%d' % (SHEET, r))
        for r in mo_coi: note(SHEET, '', '', 'Dòng không thuộc tủ nào', 'Dòng %d có số liệu nhưng không nằm dưới tủ nào' % r, '%s!%d' % (SHEET, r))
        if not tus and not thieu_ten and not mo_coi and not gioi_han:
            note(SHEET, '', '', 'Sheet phường không có tủ', 'Sheet "%s" không có dòng tủ nào (mã PE + tên tủ) — không lập sheet' % SHEET)
        if gioi_han: tus = tus[:max(0, gioi_han - da)]
        if not tus: continue
        title = _ten_sheet_phuong(SHEET, used)
        ws = wb.create_sheet(title)
        names.append(title); bysheet[SHEET] = [title]
        cv = cache.setdefault(title, {})
        # --- khung sheet: cột, in ấn, khung nhìn
        for k, d in wt.column_dimensions.items():
            nd = ws.column_dimensions[k]; nd.width = d.width; nd.hidden = d.hidden
            if d.min and d.max: nd.min, nd.max = d.min, d.max
        ws.sheet_format = copy.copy(wt.sheet_format)
        ws.page_setup.orientation = wt.page_setup.orientation; ws.page_setup.paperSize = wt.page_setup.paperSize
        ws.page_setup.fitToWidth = wt.page_setup.fitToWidth; ws.page_setup.fitToHeight = wt.page_setup.fitToHeight
        ws.page_setup.scale = wt.page_setup.scale
        ws.sheet_properties.pageSetUpPr = copy.copy(wt.sheet_properties.pageSetUpPr)
        ws.page_margins = copy.copy(wt.page_margins); ws.print_options = copy.copy(wt.print_options)
        ws.oddFooter.center.text = wt.oddFooter.center.text; ws.oddHeader.center.text = wt.oddHeader.center.text
        ws.sheet_view.view = wt.sheet_view.view; ws.sheet_view.zoomScale = wt.sheet_view.zoomScale
        ws.sheet_view.zoomScaleNormal = wt.sheet_view.zoomScaleNormal; ws.sheet_view.tabSelected = False
        for r in range(1, r0): chep_dong(ws, r, r)
        chep_gop(ws, 1, r0 - 1, 0)
        sotu = []
        for i, tu in enumerate(tus, 1):
            r = tu['row']; kids = tu['kids']; dong = '%s!%d' % (SHEET, r)
            ten_tu = str(sv('D', r)).strip()
            b0 = r0 + (i - 1) * BL                      # dòng "Tên tuyến đường" của khối tủ i
            nhan_tu = '%s · %s' % (title, ten_tu)
            def ghi(loai, nd, d=dong, ten_tu=ten_tu, huong=None, nt=nhan_tu): note(SHEET, nt, ten_tu, loai, nd, d, huong)
            sotu_dong = list(range(r0, r0 + BL)) if i < len(tus) else list(range(r0, rt + 1))   # khối cuối: bỏ dòng trống, nối chân sheet
            for k, src_r in enumerate(sotu_dong): chep_dong(ws, src_r, b0 + k)
            chep_gop(ws, r0, r0 + BL - 1, b0 - r0)
            def setf(ref, formula, value):
                ws[ref] = '=' + formula; cv[ref] = value
            # --- dòng thông tin tủ
            ws['A%d' % b0] = str(i)
            setf('B%d' % b0, '"Tên tuyến đường: "&%s%s%d' % (q, sv.L('C'), r), 'Tên tuyến đường: %s' % (sv('C', r) or ''))
            for cc, sc in (('C', 'B'), ('D', 'D'), ('E', 'E')):
                vv = '' if sv(sc, r) is None else str(sv(sc, r))
                setf('%s%d' % (cc, b0), '%s%s%d&""' % (q, sv.L(sc), r), vv)
                du = vv.strip() != '' and (cc != 'C' or re.match(r'PE\d{6,}', vv.strip().upper()))
                if not du: ws['%s%d' % (cc, b0)].fill = PatternFill('solid', fgColor=YEL)
            ap = sv('AP', r); x = '%s%s%d' % (q, sv.L('AP'), r)
            nam, loi = nam_lap_dat(ap, sv.chi_nam)
            if loi and loi[0] == 'so': ghi('Ngày lắp đặt gõ dạng số', 'Ô ngày lắp đặt là số %d định dạng ngày, đã lấy năm %s' % (loi[1], nam))
            if loi and loi[0] == 'dinh_dang': ghi('Ngày lắp đặt sai định dạng', 'Ô ngày lắp đặt ghi "%s", đã lấy năm %s' % (loi[1], nam))
            ws['I%d' % b0] = None                         # mẫu chốt: năm đầu tư để trống, năm đưa vào sử dụng = năm lắp đặt tủ
            setf('J%d' % b0, CT_NAM.format(x=x), nam)
            if nam == '':
                ws['J%d' % b0].fill = PatternFill('solid', fgColor=YEL)
                aq = sv('AQ', r)
                if isinstance(ap, str) and ap.startswith('#'):
                    ghi('Thiếu năm', 'Cột năm lắp đặt báo %s' % ap.strip(), huong='Ô lấy năm bằng công thức tra mã PE từ file liên kết ngoài: kiểm mã PE trong file đó (hoặc cập nhật liên kết) rồi chạy lại')
                else:
                    ghi('Thiếu năm', 'Chưa có năm lắp đặt' + (' (tủ tiếp nhận %s)' % aq if aq else ''))
            elif nam < 1975 or nam > nam_nay: ghi('Năm lắp đặt bất thường', 'Năm lắp đặt %s (ô ghi %r)' % (nam, ap))
            if not re.match(r'PE\d{6,}', str(sv('B', r)).strip().upper()): ghi('Thiếu mã PE', 'Mã PE trong nguồn ghi: %s' % sv('B', r), huong='Bổ sung mã PE khi có quyết định/biên bản tiếp nhận tủ, rồi chạy lại')
            if sv('E', r) in (None, ''): ghi('Thiếu địa chỉ tủ', 'Ô địa chỉ tủ để trống')
            if sv('C', r) in (None, ''): ghi('Thiếu tên tuyến', 'Ô tên tuyến của dòng tủ để trống')
            if not kids: ghi('Tủ không có đoạn tuyến', 'Không có đoạn tuyến con dưới dòng tủ; lý trình lấy từ dòng tủ')
            for k in kids:
                if sv('F', k) in (None, ''): ghi('Thiếu lý trình', 'Đoạn "%s" (dòng %d) chưa có lý trình' % (sv('C', k) or sv('D', k), k), '%s!%d' % (SHEET, k))
            same = all(str(sv('C', k)).strip() == str(sv('C', r)).strip() for k in kids)
            parts_f, parts_v = [], []
            for k in kids:
                fk = 'IF(%s%s%d&""="","%s",%s%s%d)' % (q, sv.L('F'), k, CHUA_LT, q, sv.L('F'), k)
                vk = str(sv('F', k)) if sv('F', k) not in (None, '') else CHUA_LT
                if same and len(kids) == 1: parts_f.append(fk); parts_v.append(vk)
                else:
                    kc = 'C' if sv('C', k) not in (None, '') else 'D'          # đoạn không ghi tên tuyến: lấy tên đoạn
                    if kc == 'D': ghi('Đoạn con thiếu tên đường', 'Đoạn "%s" (dòng %d) để trống tên đường, lý trình ghi theo mã đoạn' % (sv('D', k) or '', k), '%s!%d' % (SHEET, k))
                    if sv(kc, k) in (None, ''): parts_f.append(fk); parts_v.append(vk)       # không tên tuyến lẫn tên đoạn: chỉ lý trình
                    else: parts_f.append('%s%s%d&": "&%s' % (q, sv.L(kc), k, fk)); parts_v.append('%s: %s' % (sv(kc, k), vk))
            lt = '\n'.join(parts_v)
            setf('F%d' % b0, '&CHAR(10)&'.join(parts_f) if parts_f else '%s%s%d&""' % (q, sv.L('F'), r), lt if parts_f else str(sv('F', r) or ''))
            def lines(txt, w):                              # xuống dòng theo TỪ như Excel (không cắt giữa từ)
                import textwrap
                return sum(max(1, len(textwrap.wrap(s, max(4, int(w))))) for s in str(txt or '').split('\n'))
            wcol = lambda c: (wt.column_dimensions[c].width or 9)
            n = max(lines(lt, wcol('F') * 0.85), lines(sv('D', r), wcol('D') * 0.85), lines(sv('E', r), wcol('E') * 0.85),
                    lines(cv['B%d' % b0], wcol('B') * 0.85), 1)
            ws.row_dimensions[b0].height = max(28.5, round((n + 1) * 14.25, 2))        # ~14,25pt/dòng chữ Times 11
            # --- cột H: số lượng/khối lượng (dòng mẫu cũ tr -> dòng b0 + tr - 10)
            H = {}
            for tr, col in MAP.items():
                v = sv(col, r); ref = 'H%d' % (b0 + tr - 10)
                if isinstance(v, str) and v.strip() not in ('', '-', '–', '—'): ghi('Số lượng dạng chữ', 'Cột %s (%s) ghi "%s" — tính là 0' % (sv.L(col), NHAN(tr), v.strip()))
                if num(v) < 0: ghi('Số âm', 'Cột %s (%s) = %s' % (sv.L(col), NHAN(tr), vn(v)))
                if col in COT_DEM and num(v) != int(num(v)): ghi('Số lẻ ở cột đếm', 'Cột %s (%s) = %s' % (sv.L(col), NHAN(tr), vn(v)))
                if sv.L(col): setf(ref, 'N(%s%s%d)' % (q, sv.L(col), r), num(v))
                else: ws[ref] = 0
                H[tr] = num(v)
            for tr, ch in SUMROWS.items():
                setf('H%d' % (b0 + tr - 10), '+'.join('H%d' % (b0 + x - 10) for x in ch), sum(H[x] for x in ch)); H[tr] = sum(H[x] for x in ch)
            for tr in range(11, 51):
                c = ws['H%d' % (b0 + tr - 10)]
                if H[tr] != int(H[tr]): c.number_format = '0.0'
            for col in sorted(set(MAP.values()) - {'H', 'I', 'J'}):
                if kids and abs(num(sv(col, r)) - sum(num(sv(col, k)) for k in kids)) > 1e-6:
                    ghi('Dòng tủ lệch tổng đoạn con', 'Cột %s: dòng tủ = %s, tổng đoạn con = %s' % (sv.L(col), vn(num(sv(col, r))), vn(round(sum(num(sv(col, k)) for k in kids), 2))))
            for tot, parts in ((12, [13, 14]), (15, [16, 17, 18, 19, 20, 21]), (22, [23, 26, 30, 34]), (38, [39, 44, 45, 46, 47]), (48, [49, 50])):
                s_ = sum(H[x] for x in parts)
                if abs(H[tot] - s_) > 1e-6: ghi('Tổng lệch cộng thành phần', '%s: tổng = %s, cộng thành phần = %s' % (NHAN(tot), vn(H[tot]), vn(s_)))
            # --- giá trị ghi sẵn cho các công thức chép từ mẫu (T = H×S, T đầu khối = SUM)
            for k in range(len(sotu_dong)):
                rr = b0 + k
                for c in range(1, ncol + 1):
                    cell = ws.cell(rr, c); f = cell.value
                    if not (isinstance(f, str) and f.startswith('=')) or cell.coordinate in cv: continue
                    m1, m2 = _RE_HS.match(f), _RE_SUM.match(f)
                    if m1:
                        hv = cv.get('H%s' % m1.group(1), ws['H%s' % m1.group(1)].value); sv_ = ws['S%s' % m1.group(2)].value
                        cv[cell.coordinate] = num(hv) * num(sv_)
                    elif not m2: cv[cell.coordinate] = 0
            for k in range(len(sotu_dong)):
                rr = b0 + k
                for c in range(1, ncol + 1):
                    cell = ws.cell(rr, c); f = cell.value
                    m2 = _RE_SUM.match(f) if isinstance(f, str) else None
                    if m2 and cell.coordinate not in cv:
                        cv[cell.coordinate] = sum(num(cv.get('%s%d' % (m2.group(1), x), ws['%s%d' % (m2.group(1), x)].value)) for x in range(int(m2.group(2)), int(m2.group(3)) + 1))
            if not co_gia:                                   # không điền giá: bỏ đơn giá (số) cột S và công thức cột T của khối
                for k in range(len(sotu_dong)):
                    t_, s_ = ws['T%d' % (b0 + k)], ws['S%d' % (b0 + k)]
                    if t_.value is not None: t_.value = None; cv.pop(t_.coordinate, None)
                    if k > 0 and isinstance(s_.value, (int, float)): s_.value = None
            gia = num(cv.get('T%d' % b0, 0))
            alltus.append({'row': r, 'nam': nam, 'title': nhan_tu, 'sheet': SHEET, 'dia_chi': sv('E', r), 'ten': ten_tu, 'pe': sv('B', r), 'duong': sv('C', r),
                           'L51': gia, 'H': [H[x] for x in (11, 12, 15, 22, 38, 48)], 'so_doan': len(kids), 'bieu': title, 'dong_bieu': b0,
                           'src': {col: num(sv(col, r)) for col in MAP.values()}})
            sotu.append(b0)
            da += 1
            if tien_do and (da % 5 == 0 or da == tong): tien_do(da, tong, SHEET)
        # --- chân sheet: ghi chú + người lập biểu, ngay sau khối cuối
        cuoi = sotu[-1] + (rt - r0)
        if M['chan']:
            a, b = M['chan']
            for k, src_r in enumerate(range(a, b + 1)): chep_dong(ws, src_r, cuoi + 1 + k)
            chep_gop(ws, a, b, cuoi + 1 - a)
            cuoi += b - a + 1
        ws.print_area = 'A1:%s%d' % (CL(max(wt.max_column, 20)), cuoi)
        meta_in = cache.setdefault('__in__', {})
        meta_in[title] = {'tieu_de': wt.print_title_rows, 'vung': 'A1:%s%d' % (CL(max(wt.max_column, 20)), cuoi)}
        if gioi_han and da >= gioi_han: break
    if not names: raise LoiDuLieu('Không tìm thấy tủ nào (dòng có mã PE và tên tủ) trong các sheet đã chọn.')
    pe = {}
    for t in alltus:
        k = str(t['pe'] or '').strip().upper()
        if re.match(r'PE\d{6,}', k): pe.setdefault(k, []).append(t)
    for k, ds in pe.items():
        if len(ds) > 1:
            for t in ds: note(t['sheet'], t['title'], t['ten'], 'Trùng mã PE', 'Mã %s trùng với: %s' % (k, ', '.join(x['title'] for x in ds if x is not t)), '%s!%d' % (t['sheet'], t['row']))
    in_ = cache.pop('__in__', {})
    wb.remove(wt)
    out = io.BytesIO(); wb.save(out)
    tonghop = []
    for SHEET in SHEETS:
        t = [x for x in alltus if x['sheet'] == SHEET]; sv = LUOI[SHEET]
        if not t and (gioi_han or TIM[SHEET][0]): continue
        tot = [sum(x['H'][k] for x in t) for k in range(6)]
        src6 = [num(sv(c, sv.tong)) for c in ('G', 'H', 'K', 'R', 'AD', 'AM')] if sv.tong else None
        du = len(t) == len(TIM[SHEET][0])
        lech = []
        if sv.tong and du:
            for col in sorted(set(MAP.values()), key=col_idx):
                if not sv.L(col): continue
                a, b = sum(x['src'][col] for x in t), num(sv(col, sv.tong))
                if abs(a - b) > (0.999 if col not in COT_DEM else 1e-6): lech.append({'cot': sv.L(col), 'tu': round(a, 2), 'nguon': b})
        ok = None if (not sv.tong or not du) else not lech
        tonghop.append({'sheet': SHEET, 'so_tu': len(t), 'so_tu_doc_lap': dem_tu_doc_lap(sv), 'tot': tot, 'src': src6, 'khop': ok, 'du': du, 'lech': lech,
                        'gia': sum(x['L51'] for x in t), 'thieu_nam': sum(1 for x in t if x['nam'] == ''), 'bieu': bysheet.get(SHEET, [''])[0]})
    for x in alltus: x.pop('src', None)
    meta = {'kieu': 'phuong', 'quy_tac': 'v1.3 mỗi phường 1 sheet (mẫu chốt 17/12/2026; mẫu có thể là workbook kết quả)', 'bieu': names, 'co_gia': co_gia, 'names': names, 'cache': cache,
            'checks': checks, 'tus': alltus, 'bysheet': bysheet, 'tonghop': tonghop, 'in': in_}
    return out.getvalue(), meta
