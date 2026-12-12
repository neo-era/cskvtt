# -*- coding: utf-8 -*-
"""Du lieu mot cong trinh (JSON luu tren may, xuat/nhap duoc) + dung ngu canh cho bieu mau.
schema_version tang khi doi cau truc; NANG_CAP[v] chuyen v -> v+1."""
import copy, json, os, re, uuid

SCHEMA = 1
TRANG_THAI = ('app', 'dinh_kem', 'khong')
BAN = ('goc', 'sao', 'dien_tu')
TEN_BAN = {'goc': 'Bản gốc', 'sao': 'Bản sao', 'dien_tu': 'Bản điện tử'}
BEN = ('chu_dau_tu', 'giam_sat', 'thi_cong', 'thau_phu', 'thiet_ke', 'quan_ly')
TUY_CHON = ('thiet_ke', 'thau_phu')       # ben co the khong co (co=False) -> khong in
# Muc danh muc 'app' nhung danh sach rong -> tu chuyen 'khong ap dung'
RONG = {'III.1': ('thay_doi', 'Không có thay đổi thiết kế trong quá trình thi công xây dựng'),
        'III.12': ('ton_tai', 'Không có tồn tại cần sửa chữa, khắc phục')}
# Nguoi thu 2 ky BB nghiem thu hoan thanh (khoan 6 Dieu 24 ND 207): giam sat truong / chi huy truong / chu nhiem thiet ke
NGUOI_2 = {'giam_sat': ('giam_sat_truong', 'Giám sát trưởng'), 'thi_cong': ('chi_huy_truong', 'Chỉ huy trưởng'), 'thau_phu': ('chi_huy_truong', 'Chỉ huy trưởng'), 'thiet_ke': ('chu_nhiem_tk', 'Chủ nhiệm thiết kế')}
# Nguoi truc tiep ky BB nghiem thu cong viec (khoan 5 Dieu 22): giam sat truc tiep / phu trach ky thuat thi cong
TEN_TRUC_TIEP = {'giam_sat': 'Người trực tiếp giám sát thi công xây dựng', 'thi_cong': 'Người trực tiếp phụ trách kỹ thuật thi công',
                 'thau_phu': 'Người trực tiếp phụ trách kỹ thuật thi công của nhà thầu phụ'}
TEN_BEN = {'chu_dau_tu': 'Đại diện chủ đầu tư', 'giam_sat': 'Đại diện nhà thầu giám sát thi công xây dựng',
           'thi_cong': 'Đại diện nhà thầu thi công xây dựng', 'thau_phu': 'Đại diện nhà thầu phụ thi công xây dựng', 'thiet_ke': 'Đại diện nhà thầu thiết kế xây dựng',
           'quan_ly': 'Đại diện đơn vị quản lý, sử dụng'}
TEN_KY = {'chu_dau_tu': 'CHỦ ĐẦU TƯ', 'giam_sat': 'TƯ VẤN GIÁM SÁT', 'thi_cong': 'NHÀ THẦU THI CÔNG', 'thau_phu': 'NHÀ THẦU PHỤ',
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
         'cong_trinh': {'ten': ten, 'dia_diem': '', 'dia_danh': 'TP. Hồ Chí Minh', 'loai': '', 'cap': '', 'loai_cap': '', 'qd_duyet': '', 'goi_thau': '', 'bao_hanh_tb': '',
                        'ngay_khoi_cong': '', 'ngay_hoan_thanh': '', 'ngay_nt_hoan_thanh': '', 'bao_hanh_thang': 12},
         'hop_dong': {'so': '', 'ngay': '', 'gia_tri': None},
         'ben': {k: {'ten': '', 'dai_dien': '', 'chuc_vu': '', 'nguoi_nt': '', 'chuc_vu_nt': '',
                     'giam_sat_truong': '', 'chi_huy_truong': '', 'chu_nhiem_tk': '', 'nguoi_lap': '', 'co': k != 'thau_phu', 'ly_do_khong': ''} for k in BEN},
         'can_cu': list(doc_json('ct_mau.json')['can_cu_mac_dinh']),
         'danh_muc': {}, 'kl': [], 'dot': [], 'vat_lieu': [], 'thay_doi': [], 'ton_tai': [], 'ban_ve': [],
         'ht': {'doi_tuong': '', 'dia_diem': '',
                'dk_a': 'Đạt; khối lượng hoàn thành theo Bảng tổng hợp khối lượng hoàn thành kèm theo.',
                'dk_b': '', 'dk_c': '', 'dk_d': '',
                'danh_gia': 'Công trình được thi công phù hợp với yêu cầu của thiết kế xây dựng, chỉ dẫn kỹ thuật và các yêu cầu khác của hợp đồng xây dựng.',
                'pccc': '', 'pham_vi': '',
                'ket_luan': 'Chấp nhận nghiệm thu hoàn thành công trình để đưa vào sử dụng.'},
         'mau_rieng': {}}
    for nh in dm['pl7']:
        for m in nh['muc']:
            d['danh_muc'][m['so']] = {'trang_thai': m['mac_dinh'], 'so_ngay': '', 'ban': 'goc', 'dien_tu': True, 'so_trang': '', 'ly_do': m.get('ly_do', ''), 'ghi_chu': ''}
    for m in dm['pl10']:
        d['danh_muc']['X.' + m['so']] = {'trang_thai': m['mac_dinh'], 'so_ngay': '', 'ban': 'sao', 'dien_tu': True, 'so_trang': '', 'ly_do': m.get('ly_do', ''), 'ghi_chu': ''}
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
    cu = {'Nghị định số 207/2026/NĐ-CP ngày 15/6/2026 của Chính phủ quy định chi tiết một số nội dung về quản lý chất lượng, thi công xây dựng và bảo trì công trình xây dựng': 1,
          'Quyết định phê duyệt dự án/Báo cáo kinh tế - kỹ thuật số {cong_trinh.qd_duyet}': 2}
    mac = goc['can_cu']
    d['can_cu'] = [mac[cu[x]] if x in cu else x for x in (d.get('can_cu') or [])]   # sua cau mac dinh cu (sai trich yeu)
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
                out.append(_dong_dm(d, m['so'], m))
    else:
        for m in dm['pl10']:
            out.append(_dong_dm(d, 'X.' + m['so'], m))
    return out


def trang_thai(d, key, m):
    """Trang thai thuc te cua 1 muc danh muc -> (trang_thai, ly_do). Muc 'app' ma danh sach rong -> 'khong'."""
    st = d['danh_muc'].get(key, {}); tt = st.get('trang_thai', m['mac_dinh']); ly = st.get('ly_do') or ''
    if tt == 'app' and key in RONG and not d.get(RONG[key][0]): return 'khong', RONG[key][1]
    return tt, ly


def _dong_dm(d, key, m):
    st = d['danh_muc'].get(key, {}); tt, ly = trang_thai(d, key, m)
    if tt == 'khong':
        return {'so': m['so'], 'ten': m['ten'], 'so_ngay': '', 'ban': '', 'dien_tu': '', 'so_trang': '', 'ghi_chu': 'Không áp dụng: ' + ly.strip()}
    return {'so': m['so'], 'ten': m['ten'], 'so_ngay': st.get('so_ngay', '') if tt == 'dinh_kem' else 'Kèm theo hồ sơ này',
            'ban': TEN_BAN.get(st.get('ban', 'goc'), ''), 'dien_tu': 'Có' if st.get('dien_tu', True) else '',
            'so_trang': st.get('so_trang', ''), 'ghi_chu': st.get('ghi_chu', '')}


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
        dn = dt.get('ngay_de_nghi') or ''
        if dn and dn > n: loi.append('Đợt %d: ngày văn bản đề nghị nghiệm thu %s sau ngày nghiệm thu %s' % (i, dn, n))
    for lo in d['vat_lieu']:
        n = lo.get('ngay') or ''
        if n and ht and n > ht: loi.append('Lô vật tư "%s": ngày nghiệm thu %s sau ngày nghiệm thu hoàn thành' % (lo.get('ten', ''), n))
    return loi


def _ngay(s):
    try: y, m, dd = str(s)[:10].split('-'); return '%s/%s/%s' % (dd, m, y)
    except ValueError: return s or ''


def ngu_canh(d, them=None):
    ct = d['cong_trinh']
    ngay_lap = ct.get('ngay_nt_hoan_thanh') or ct.get('ngay_hoan_thanh') or ''
    c = {'cong_trinh': ct, 'hop_dong': d['hop_dong'], 'ben': d['ben'], 'ht': dict(d['ht']), 'ngay_lap': ngay_lap,
         'nam_lap': (ngay_lap or '')[:4], 'so_hieu': 'Số: ……/BB'}
    c['ht']['dia_diem'] = c['ht'].get('dia_diem') or ct.get('dia_diem', '')
    c['ht']['doi_tuong_tieu_de'] = 'CÔNG TRÌNH'
    c['ht']['phu_luc_ton_tai'] = '; Phụ lục các tồn tại cần sửa chữa, khắc phục' if d['ton_tai'] else ''
    if not (c['ht'].get('dk_b') or '').strip():                 # tu tom tat tu cac dot da nghiem thu
        ds = ['%s ngày %s' % (('biên bản ' + x['so_hieu']) if x.get('so_hieu') else 'biên bản', _ngay(x.get('ngay'))) for x in d['dot'] if x.get('ngay')]
        c['ht']['dk_b'] = ('Đã nghiệm thu %d công việc xây dựng trong quá trình thi công (%s).' % (len(ds), '; '.join(ds))) if ds else ''
    pv = (c['ht'].get('pham_vi') or '').strip().rstrip('.')
    c['ht']['ket_luan_dk'] = (' Các tồn tại nêu tại Phụ lục kèm theo phải được sửa chữa, khắc phục trong thời hạn ghi tại Phụ lục' +
                              ('; giới hạn phạm vi sử dụng công trình: %s.' % pv if pv else '.')) if d['ton_tai'] else ''
    qd = re.sub(r'^\s*(quyết định|qđ)\s*(số)?\s*', '', ct.get('qd_duyet') or '', flags=re.I)   # tranh "Quyết định số Quyết định số"
    ct = dict(ct, qd_duyet=qd)
    bh = (ct.get('bao_hanh_tb') or '').strip()
    c['cong_trinh'] = dict(ct, bh_tb=('; thiết bị bảo hành theo hợp đồng: ' + bh) if bh else '',
                           hd_bia=('Hợp đồng số ' + d['hop_dong']['so']) if d['hop_dong'].get('so') else '',
                           goi_bia=('Gói thầu: ' + ct['goi_thau']) if ct.get('goi_thau') else '')
    if them: c.update(them)
    return c
