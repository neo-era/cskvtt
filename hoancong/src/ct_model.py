# -*- coding: utf-8 -*-
"""Du lieu mot cong trinh (JSON luu tren may, xuat/nhap duoc) + dung ngu canh cho bieu mau.
schema_version tang khi doi cau truc; NANG_CAP[v] chuyen v -> v+1."""
import copy, json, os, re, uuid

SCHEMA = 1
TRANG_THAI = ('app', 'dinh_kem', 'khong')
BAN = ('goc', 'sao', 'dien_tu')
TEN_BAN = {'goc': 'Bản gốc', 'sao': 'Bản sao', 'dien_tu': 'Bản điện tử'}
BEN = ('chu_dau_tu', 'giam_sat', 'thi_cong', 'thiet_ke', 'quan_ly')
# Nguoi thu 2 ky BB nghiem thu hoan thanh (khoan 6 Dieu 24 ND 207): giam sat truong / chi huy truong / chu nhiem thiet ke
NGUOI_2 = {'giam_sat': ('giam_sat_truong', 'Giám sát trưởng'), 'thi_cong': ('chi_huy_truong', 'Chỉ huy trưởng'), 'thiet_ke': ('chu_nhiem_tk', 'Chủ nhiệm thiết kế')}
# Nguoi truc tiep ky BB nghiem thu cong viec (khoan 5 Dieu 22): giam sat truc tiep / phu trach ky thuat thi cong
TEN_TRUC_TIEP = {'giam_sat': 'Người trực tiếp giám sát thi công xây dựng', 'thi_cong': 'Người trực tiếp phụ trách kỹ thuật thi công'}
TEN_BEN = {'chu_dau_tu': 'Đại diện chủ đầu tư', 'giam_sat': 'Đại diện nhà thầu giám sát thi công xây dựng',
           'thi_cong': 'Đại diện nhà thầu thi công xây dựng', 'thiet_ke': 'Đại diện nhà thầu thiết kế xây dựng',
           'quan_ly': 'Đại diện đơn vị quản lý, sử dụng'}
TEN_KY = {'chu_dau_tu': 'CHỦ ĐẦU TƯ', 'giam_sat': 'TƯ VẤN GIÁM SÁT', 'thi_cong': 'NHÀ THẦU THI CÔNG',
          'thiet_ke': 'NHÀ THẦU THIẾT KẾ', 'quan_ly': 'ĐƠN VỊ QUẢN LÝ, SỬ DỤNG'}
SAI_SO = 0.001
_DIR = os.path.dirname(os.path.abspath(__file__))


def doc_json(ten):
    return json.load(open(os.path.join(_DIR, ten), encoding='utf-8'))


def ma():
    return uuid.uuid4().hex[:12]


def moi(ten=''):
    dm = doc_json('ct_danhmuc.json')
    d = {'schema_version': SCHEMA, 'id': ma(), 'rev': 0, 'ten': ten,
         'cong_trinh': {'ten': ten, 'dia_diem': '', 'dia_danh': 'TP. Hồ Chí Minh', 'loai_cap': '', 'qd_duyet': '',
                        'ngay_khoi_cong': '', 'ngay_hoan_thanh': '', 'ngay_nt_hoan_thanh': '', 'bao_hanh_thang': 12},
         'hop_dong': {'so': '', 'ngay': '', 'gia_tri': None},
         'ben': {k: {'ten': '', 'dai_dien': '', 'chuc_vu': '', 'nguoi_nt': '', 'chuc_vu_nt': '',
                     'giam_sat_truong': '', 'chi_huy_truong': '', 'chu_nhiem_tk': '', 'nguoi_lap': '', 'co': True, 'ly_do_khong': ''} for k in BEN},
         'can_cu': list(doc_json('ct_mau.json')['can_cu_mac_dinh']),
         'danh_muc': {}, 'kl': [], 'dot': [], 'vat_lieu': [], 'thay_doi': [], 'ton_tai': [],
         'ht': {'doi_tuong': 'Toàn bộ công trình theo hồ sơ thiết kế được duyệt', 'dia_diem': '',
                'danh_gia': 'Công trình được thi công hoàn thành đúng thiết kế xây dựng được duyệt; các công việc, bộ phận đã được nghiệm thu; kết quả thí nghiệm, kiểm tra đạt yêu cầu; đủ điều kiện nghiệm thu đưa vào sử dụng.',
                'pccc': 'Công trình không thuộc diện phải thẩm duyệt, nghiệm thu về phòng cháy, chữa cháy; đảm bảo an toàn điện khi vận hành.',
                'ket_luan': 'Chấp nhận nghiệm thu hoàn thành công trình để đưa vào sử dụng.'},
         'mau_rieng': {}}
    for nh in dm['pl7']:
        for m in nh['muc']:
            d['danh_muc'][m['so']] = {'trang_thai': m['mac_dinh'], 'so_ngay': '', 'ban': 'goc', 'so_trang': '', 'ly_do': m.get('ly_do', ''), 'ghi_chu': ''}
    for m in dm['pl10']:
        d['danh_muc']['X.' + m['so']] = {'trang_thai': m['mac_dinh'], 'so_ngay': '', 'ban': 'goc', 'so_trang': '', 'ly_do': m.get('ly_do', ''), 'ghi_chu': ''}
    return d


NANG_CAP = {}          # vd NANG_CAP[1] = lambda d: (...doi cau truc...) ; d['schema_version'] = 2


def nap(chuoi):
    """JSON (str/bytes) -> cong trinh hop le, da nang cap. Loi -> ValueError ro rang."""
    if isinstance(chuoi, (bytes, bytearray)):
        if len(chuoi) > 20 * 1024 * 1024: raise ValueError('File công trình quá lớn (> 20 MB)')
        chuoi = chuoi.decode('utf-8-sig')
    try: d = json.loads(chuoi)
    except Exception as e: raise ValueError('File công trình không đọc được (JSON lỗi): %s' % e)
    if not isinstance(d, dict) or 'schema_version' not in d or 'cong_trinh' not in d:
        raise ValueError('Không phải file công trình của app (thiếu schema_version/cong_trinh)')
    v = d['schema_version']
    if not isinstance(v, int) or v > SCHEMA:
        raise ValueError('File công trình bản %s mới hơn app (bản %d) — cập nhật app (Ctrl + F5)' % (v, SCHEMA))
    while v < SCHEMA:
        d = NANG_CAP[v](d); v = d['schema_version']
    goc = moi()
    for k, val in goc.items():                        # bo sung khoa thieu (file cu/thieu)
        if k not in d: d[k] = val
        elif isinstance(val, dict) and isinstance(d[k], dict):
            for k2, v2 in val.items(): d[k].setdefault(k2, v2)
    for x in d['kl']: x.setdefault('id', ma())
    return d


# ---------------- ngu canh cho bieu mau ----------------
def _so(x):
    try: return float(x)
    except (TypeError, ValueError): return None


def kl_tt(x):
    v = _so(x.get('kl_tt'))
    return _so(x.get('kl_tk')) if v is None else v


def dong_danh_muc(d, pl):
    dm = doc_json('ct_danhmuc.json'); out = []
    if pl == 'pl7':
        for nh in dm['pl7']:
            out.append({'nhom': True, 'so': nh['nhom'], 'ten': nh['ten_nhom']})
            for m in nh['muc']:
                st = d['danh_muc'].get(m['so'], {})
                out.append(_dong_dm(m, st))
    else:
        for m in dm['pl10']:
            st = d['danh_muc'].get('X.' + m['so'], {})
            out.append(_dong_dm(m, st))
    return out


def _dong_dm(m, st):
    tt = st.get('trang_thai', m['mac_dinh'])
    if tt == 'khong':
        return {'so': m['so'], 'ten': m['ten'], 'so_ngay': '', 'ban': '', 'so_trang': '', 'ghi_chu': 'Không áp dụng: ' + (st.get('ly_do') or '').strip()}
    return {'so': m['so'], 'ten': m['ten'], 'so_ngay': st.get('so_ngay', '') if tt == 'dinh_kem' else 'Kèm theo hồ sơ này',
            'ban': TEN_BAN.get(st.get('ban', 'goc'), ''), 'so_trang': st.get('so_trang', ''), 'ghi_chu': st.get('ghi_chu', '')}


def dong_kl(d):
    out = []; i = 0
    for x in d['kl']:
        if x.get('nhom'):
            out.append({'nhom': True, 'stt': x.get('stt', ''), 'noi_dung': x.get('noi_dung', '')}); continue
        i += 1; tk = _so(x.get('kl_tk')); tt = kl_tt(x)
        out.append({'stt': x.get('stt') or i, 'noi_dung': x.get('noi_dung', ''), 'dv': x.get('dv', ''),
                    'kl_tk': tk, 'kl_tt': tt, 'chenh': (round(tt - tk, 6) if tk is not None and tt is not None else None),
                    'ghi_chu': x.get('ghi_chu', '')})
    return out


def dong_dot(d, dot):
    idx = {x['id']: x for x in d['kl']}; out = []; i = 0
    for kid, kl in (dot.get('dong') or {}).items():
        x = idx.get(kid)
        if not x: continue
        i += 1
        out.append({'stt': i, 'noi_dung': x.get('noi_dung', ''), 'dv': x.get('dv', ''), 'kl': _so(kl), 'ghi_chu': ''})
    return out


def doi_chieu_dot(d):
    """Sum KL cac dot so KL thuc te -> [(noi_dung, tong_dot, kl_tt)] cac dong lech."""
    tong = {}
    for dt in d['dot']:
        for kid, kl in (dt.get('dong') or {}).items():
            tong[kid] = tong.get(kid, 0) + (_so(kl) or 0)
    lech = []
    for x in d['kl']:
        if x.get('nhom'): continue
        tt = kl_tt(x) or 0; s = tong.get(x['id'], 0)
        if abs(s - tt) > SAI_SO: lech.append((x.get('noi_dung', ''), round(s, 6), tt))
    return lech


def kiem_ngay(d):
    """Loi chan tao: ngay nghiem thu dot ngoai [khoi cong, nghiem thu hoan thanh]."""
    ct = d['cong_trinh']; kc, ht = ct.get('ngay_khoi_cong') or '', ct.get('ngay_nt_hoan_thanh') or ''; loi = []
    for i, dt in enumerate(d['dot'], 1):
        n = dt.get('ngay') or ''
        if not n: continue
        if kc and n < kc: loi.append('Đợt %d: ngày nghiệm thu %s trước ngày khởi công %s' % (i, n, kc))
        if ht and n > ht: loi.append('Đợt %d: ngày nghiệm thu %s sau ngày nghiệm thu hoàn thành %s' % (i, n, ht))
    for lo in d['vat_lieu']:
        n = lo.get('ngay') or ''
        if n and ht and n > ht: loi.append('Lô vật tư "%s": ngày nghiệm thu %s sau ngày nghiệm thu hoàn thành' % (lo.get('ten', ''), n))
    return loi


def ngu_canh(d, them=None):
    ct = d['cong_trinh']
    ngay_lap = ct.get('ngay_nt_hoan_thanh') or ct.get('ngay_hoan_thanh') or ''
    c = {'cong_trinh': ct, 'hop_dong': d['hop_dong'], 'ben': d['ben'], 'ht': dict(d['ht']), 'ngay_lap': ngay_lap,
         'nam_lap': (ngay_lap or '')[:4], 'so_hieu': 'Số: ……/BB'}
    c['ht']['dia_diem'] = c['ht'].get('dia_diem') or ct.get('dia_diem', '')
    c['ht']['doi_tuong_tieu_de'] = 'CÔNG TRÌNH'
    c['ht']['phu_luc_ton_tai'] = '; Phụ lục các tồn tại cần sửa chữa, khắc phục' if d['ton_tai'] else ''
    if them: c.update(them)
    return c
