# Kiểm tab "Tài sản theo tủ" (src/dmts.py, src/dmts_web.py) — tiêu chí trong DANHMUCTS.md
# Chạy: python3 tests/test_dmts.py <mẫu Danh mục tài sản.xlsx> <file Tách khối lượng CSTT.xlsx> [thư mục kết quả skill gốc]
# Dữ liệu thật để NGOÀI repo (repo công khai). Cần LibreOffice (soffice) cho phép kiểm tính lại công thức.
import sys, os, io, re, json, time, zipfile, shutil, subprocess, tempfile, datetime
HERE = os.path.dirname(os.path.abspath(__file__)); SRC = os.path.join(HERE, '..', 'src'); FONTS = os.path.join(HERE, '..', 'fonts')
sys.path.insert(0, SRC)
import openpyxl, dmts, xuat_pdf
from lxml import etree

ok = n = 0; loi = []
def T(ten, dk, chi=None):
    global ok, n
    n += 1
    if dk: ok += 1; print('  ĐẠT ', ten)
    else: loi.append(ten); print('  LỖI ', ten, '' if chi is None else ':: ' + str(chi)[:400])

MAU, NGUON = open(sys.argv[1], 'rb').read(), open(sys.argv[2], 'rb').read()
GOC = sys.argv[3] if len(sys.argv) > 3 else None
TMP = tempfile.mkdtemp(prefix='tdmts_')

def kiem_xml(out, nguon):
    """Phần khung: parse được, mọi tiền tố trong mc:Ignorable có khai báo; phần không phải khung giữ nguyên byte."""
    za, zb = zipfile.ZipFile(io.BytesIO(nguon)), zipfile.ZipFile(io.BytesIO(out))
    doi = [x for x in za.namelist() if za.read(x) != zb.read(x)]
    sai = []
    for p in zb.namelist():                                   # mọi phần XML phải parse được (namespace đủ khai báo)
        if p.endswith(('.xml', '.rels')) and (p in doi or p not in za.namelist()):
            try: etree.fromstring(zb.read(p))
            except Exception as e: sai.append('%s: %s' % (p, e))
    for p in ('xl/styles.xml', 'xl/workbook.xml', '[Content_Types].xml', 'xl/_rels/workbook.xml.rels'):
        if p not in zb.namelist(): continue
        root = etree.fromstring(zb.read(p))
        ig = root.get('{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable')
        for pre in (ig or '').split():
            if pre not in (root.nsmap or {}): sai.append('%s: thiếu khai báo %s' % (p, pre))
    return doi, sai

def lo_tinh_lai(xlsx_bytes, ten):
    """Bỏ giá trị ghi sẵn của ô công thức trong các sheet mới -> LibreOffice tính lại -> đọc giá trị."""
    z = zipfile.ZipFile(io.BytesIO(xlsx_bytes)); o = io.BytesIO()
    with zipfile.ZipFile(o, 'w', zipfile.ZIP_DEFLATED) as zo:
        for p in z.namelist():
            b = z.read(p)
            if re.match(r'xl/worksheets/dmts\d+\.xml$', p):
                b = re.sub(rb'(<f>[^<]*</f>)<v>[^<]*</v>', rb'\1', b).replace(b' t="str"', b'')
            zo.writestr(p, b)
    f = os.path.join(TMP, ten + '.xlsx'); open(f, 'wb').write(o.getvalue())
    d = os.path.join(TMP, 'lo_' + ten); os.makedirs(d, exist_ok=True)
    subprocess.run(['soffice', '--headless', '--calc', '--convert-to', 'xlsx', '--outdir', d, f], capture_output=True, timeout=900)
    return openpyxl.load_workbook(os.path.join(d, ten + '.xlsx'), data_only=True, keep_links=False)

def so_sanh_cache(wbv, meta):
    lech = []
    for t in meta['bieu']:
        ws = wbv[t]
        for ref, v in meta['cache'][t].items():
            w = ws[ref].value
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                if not isinstance(w, (int, float)) or abs(w - v) > 1e-6: lech.append((t, ref, v, w))
            elif (v or '') != (w if w is not None else ''): lech.append((t, ref, v, w))
    return lech

# ===================================================================== 1. Dữ liệu thật
print('1. Dữ liệu thật')
t0 = time.time(); built, meta = dmts.dung(MAU, NGUON); t1 = time.time(); ket = dmts.chen(built, NGUON, meta); t2 = time.time()
print('    dựng %.1f s, chèn %.1f s, %d biểu, %d tồn tại' % (t1 - t0, t2 - t1, len(meta['bieu']), len(meta['checks'])))
tc = dmts.tieu_chi(NGUON, ket, meta)
for ten, d, gc in tc: T('[tiêu chí trong app] %s (%s)' % (ten, gc), d or ten in ('Không trùng mã PE',))
wbsrc = openpyxl.load_workbook(io.BytesIO(NGUON), data_only=True, read_only=True)
dem = sum(dmts.dem_tu_doc_lap(dmts.Luoi(wbsrc[s])) for s in dmts.sheet_phuong(wbsrc))
T('TC1: số biểu = số tủ đếm độc lập (%d)' % dem, len(meta['bieu']) == dem)
T('TC1: không lấy dòng tổng "pe"', not any(str(t['pe']).strip() == 'pe' for t in meta['tus']))
doi, sai = kiem_xml(ket, NGUON)
T('TC3: chỉ 4 phần khung thay đổi; XML khung parse được, mc:Ignorable đủ khai báo', set(doi) <= {'[Content_Types].xml', 'xl/_rels/workbook.xml.rels', 'xl/workbook.xml', 'xl/styles.xml'} and not sai, (doi, sai))
st = zipfile.ZipFile(io.BytesIO(NGUON)).read('xl/styles.xml').decode(); st2 = zipfile.ZipFile(io.BytesIO(ket)).read('xl/styles.xml').decode()
ext = re.findall(r'<extLst>.*?</extLst>', st, re.S)
T('TC3: extLst của styles.xml nguồn giữ nguyên byte', all(e in st2 for e in ext))
T('TC5: năm chỉ là số năm hoặc trống', all(t['nam'] == '' or (isinstance(t['nam'], int) and 1900 <= t['nam'] <= 2100) for t in meta['tus']))
thieu = {c['title'] for c in meta['checks'] if c['loai'] == 'Thiếu năm'}
T('TC5: tủ thiếu năm ↔ có trong Tồn tại', thieu == {t['title'] for t in meta['tus'] if t['nam'] == ''})
wbk = openpyxl.load_workbook(io.BytesIO(built))
w0 = openpyxl.load_workbook(io.BytesIO(MAU))['Danh muc tai san']; oy = [c for c in ('I10', 'J10') if w0[c].fill.fgColor.rgb == dmts.YEL]
vang = [t['title'] for t in meta['tus'] if t['nam'] == '' and any(wbk[t['title']][c].fill.fgColor.rgb != dmts.YEL for c in oy)]
vang += [t['title'] for t in meta['tus'] if t['nam'] != '' and any(wbk[t['title']][c].fill.fgColor.rgb == dmts.YEL for c in oy)]
T('TC5: ô năm thiếu giữ vàng, ô có năm bỏ vàng (%s)' % ','.join(oy), oy and not vang, vang[:3])
thieu_dc = [t['title'] for t in meta['tus'] if not t['dia_chi']]
T('ô còn thiếu (địa chỉ trống) giữ vàng', thieu_dc and all(wbk[x]['E10'].fill.fgColor.rgb == dmts.YEL for x in thieu_dc) if w0['E10'].fill.fgColor.rgb == dmts.YEL else True, thieu_dc)
T('Tồn tại có dòng nguồn và hướng xử lý', all(c['huong'] for c in meta['checks']) and all(c['dong'] for c in meta['checks'] if c['title'] not in ('', '(Bảng giá)')))
# tiêu chí 8: so với kết quả skill gốc (bỏ qua công thức năm I10/J10 đã sửa và tên sheet chuẩn hoá NFC)
if GOC:
    import unicodedata
    fg = [f for f in os.listdir(GOC) if f.startswith('Danh mục tài sản theo tủ') and f.endswith('.xlsx')][0]
    wg = openpyxl.load_workbook(os.path.join(GOC, fg)); wm = openpyxl.load_workbook(io.BytesIO(ket))
    tg = {unicodedata.normalize('NFC', x): x for x in wg.sheetnames}
    khac = []
    for nm in wm.sheetnames:
        if nm not in tg: khac.append(('thiếu sheet', nm)); continue
        a, b = wg[tg[nm]], wm[nm]
        for row in a.iter_rows():
            for c in row:
                d = b[c.coordinate]
                if c.coordinate in ('I10', 'J10') and nm in meta['bieu']: continue
                if c.coordinate == 'F10' and nm in meta['bieu']: continue      # công thức lý trình thêm IF(…="","(chưa có lý trình)",…) — giá trị kiểm riêng bên dưới
                bo_mau = c.coordinate in ('C10', 'E10') and nm in meta['bieu']          # ô còn thiếu giữ vàng (sửa theo Chốt 2)
                ka = (c.value, c.number_format, c.font.b, c.font.sz, None if bo_mau else (c.fill.fgColor.rgb if c.fill.fill_type else None), c.alignment.horizontal, c.border.left.style)
                kb = (d.value, d.number_format, d.font.b, d.font.sz, None if bo_mau else (d.fill.fgColor.rgb if d.fill.fill_type else None), d.alignment.horizontal, d.border.left.style)
                if ka != kb: khac.append((nm, c.coordinate, ka, kb))
    T('TC8: trùng kết quả skill gốc từng ô (giá trị, công thức, kiểu) — trừ công thức năm và lý trình đã sửa', not khac, khac[:3])
    wv = openpyxl.load_workbook(os.path.join(GOC, fg), data_only=True); lt = []
    for nm in meta['bieu']:
        g_ = wv[tg[nm]]['F10'].value or ''; m_ = meta['cache'][nm]['F10']
        if m_.replace(dmts.CHUA_LT, '') != str(g_) and not (dmts.CHUA_LT in m_ and m_.replace(dmts.CHUA_LT, '').rstrip() == str(g_).rstrip()): lt.append((nm, g_, m_))
    T('lý trình (F10) trùng giá trị skill gốc; đoạn trống ghi "(chưa có lý trình)"', not lt, lt[:3])
# tiêu chí 4: LibreOffice tính lại = giá trị ghi sẵn (thử 25 tủ đầu cho nhanh)
b2, m2 = dmts.dung(MAU, NGUON, gioi_han=25); k2 = dmts.chen(b2, NGUON, m2)
lech = so_sanh_cache(lo_tinh_lai(k2, 'thu25'), m2)
T('TC4: LibreOffice tính lại công thức = giá trị ghi sẵn (25 tủ)', not lech, lech[:5])
T('Thử 25 tủ: không đối chiếu dòng tổng phường (chưa đủ tủ)', all(t['khop'] is None for t in m2['tonghop']))

# ===================================================================== 2. PDF + báo cáo (qua dmts_web như trong trình duyệt)
print('2. PDF theo phường + báo cáo')
import dmts_web as W
W.OUT = os.path.join(TMP, 'web'); os.makedirs(W.OUT, exist_ok=True)
open(os.path.join(W.OUT, 'mau.xlsx'), 'wb').write(MAU); open(os.path.join(W.OUT, 'nguon.xlsx'), 'wb').write(NGUON)
t0 = time.time(); r = json.loads(W.chay('lap', json.dumps({'ten': 'Q10/Q11:*', 'ten_nguon': 'Tách KL'})))
T('lệnh lap chạy được, tên file lọc ký tự cấm', r['ok'] and r['file'] == 'Danh mục tài sản theo tủ - Q10 Q11.xlsx', r.get('error') or r.get('file'))
sh = list(r['bysheet'])
p = json.loads(W.chay('pdf', json.dumps({'sheet': sh[0], 'fonts': FONTS})))
kp = dmts.kiem_pdf(open(os.path.join(W.OUT, 'phuong.pdf'), 'rb').read(), r['bysheet'][sh[0]])
T('TC6: PDF phường đủ biểu, lặp tiêu đề mọi trang, không ô lỗi, không cảnh báo cắt chữ (%s)' % kp, kp['dat'] and p['kiem']['dat'] and not p['canh_bao'], (kp, p.get('canh_bao')))
for s in sh[1:]: json.loads(W.chay('pdf', json.dumps({'sheet': s, 'fonts': FONTS})))
b = json.loads(W.chay('bao_cao', json.dumps({'fonts': FONTS}))); tg = time.time() - t0
wr = openpyxl.load_workbook(os.path.join(W.OUT, 'bao_cao.xlsx'))
w3s = wr['Tồn tại']; hd = [w3s.cell(4, j).value for j in range(1, 9)]
dong_tt = [[w3s.cell(r_, j).value for j in range(1, 9)] for r_ in range(5, w3s.max_row + 1) if w3s.cell(r_, 2).value]
T('báo cáo Tồn tại có cột Dòng nguồn + Hướng xử lý, mọi dòng có hướng xử lý; số kiểu VN', hd[6:] == ['Dòng nguồn', 'Hướng xử lý'] and all(x[7] for x in dong_tt) and not any(re.search(r'\d\.\d(?!\d\d)', str(x[5])) and not re.search(r'\d\.\d{3}', str(x[5])) for x in dong_tt), (hd, dong_tt[:2]))
T('TC7: báo cáo có 3 sheet + PDF', b['ok'] and wr.sheetnames == ['Tổng hợp', 'Danh sách tủ', 'Tồn tại'] and os.path.getsize(os.path.join(W.OUT, 'bao_cao.pdf')) > 1000)
T('TC10: toàn bộ (dựng + chèn + PDF 7 phường + báo cáo) < 75 s trên máy (%.0f s); đo thật trên trình duyệt bằng Playwright' % tg, tg < 75)
open(os.path.join(TMP, 'kq.xlsx'), 'wb').write(open(os.path.join(W.OUT, 'ket_qua.xlsx'), 'rb').read())
pr = subprocess.run(['soffice', '--headless', '--convert-to', 'csv', '--outdir', TMP, os.path.join(TMP, 'kq.xlsx')], capture_output=True, timeout=600)
T('LibreOffice mở được file kết quả', os.path.exists(os.path.join(TMP, 'kq.csv')), pr.stderr[-300:])

# ===================================================================== 3. Ca xấu (file tổng hợp)
print('3. Ca xấu')
_w = openpyxl.load_workbook(io.BytesIO(NGUON), read_only=True, data_only=True)
TD = [list(r) for r in _w[dmts.sheet_phuong(_w)[0]].iter_rows(min_row=1, max_row=5, values_only=True)]; _w.close()
def nguon_gia(sua=None):
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    for ten in ('25.Phường A(QX)', '26.Phường B(QX)'):
        ws = wb.create_sheet(ten)
        for r_, row in enumerate(TD, 1):                                  # tiêu đề dòng 1–5 chép từ file nguồn thật
            for j, v in enumerate(row, 1):
                if v is not None: ws.cell(r_, j, v)
    a, b = wb['25.Phường A(QX)'], wb['26.Phường B(QX)']
    def tu(ws, r, pe, ten, ap, k=4, kids=1, g=100):
        ws.cell(r, 2, pe); ws.cell(r, 3, 'Đường X'); ws.cell(r, 4, ten); ws.cell(r, 5, 'Địa chỉ'); ws['AP%d' % r] = ap; ws['K%d' % r] = k; ws['G%d' % r] = g
        for j in range(kids): ws.cell(r + 1 + j, 3, 'Đường X'); ws.cell(r + 1 + j, 6, 'Km0-Km1'); ws['K%d' % (r + 1 + j)] = k / kids; ws['G%d' % (r + 1 + j)] = g / kids
        return r + 1 + kids
    r = 7
    r = tu(a, r, 'PE02000000001', 'Tủ: A/1', 2015)                 # năm gõ số thường
    r = tu(a, r, 'PE02000000002', 'Tủ dài tên quá mức cho phép của Excel nhiều chữ', 43831)   # số seri ngày không định dạng
    r = tu(a, r, 'PE02000000003', 'tủ b', '2020-05-01')            # chuỗi ISO
    r = tu(a, r, 'PE02000000004', 'Tủ dài tên quá mức cho phép của Excel nhiều chữ KHÁC', '01/13/2020')   # ngày sai, tên trùng sau khi cắt
    r = tu(a, r, 'PE02000000005', 'TỦ B', '#N/A')                  # trùng tên không phân biệt hoa thường
    r = tu(a, r, 'PE', 'Tủ mới\ntiếp nhận', None)                  # chỉ ghi PE, tên có xuống dòng
    a.cell(r, 2, 'PE02000000099'); r += 1                          # có mã nhưng thiếu tên tủ
    a.cell(r, 3, 'Đường mồ côi'); a['K%d' % r] = 3; r += 1          # dòng mồ côi (sau tủ thiếu tên)
    r = tu(a, r, 'PE02000000006', 'Tủ chữ', 2030); a['L%d' % (r - 2)] = '12'; a['M%d' % (r - 2)] = -2; a['R%d' % (r - 2)] = 1.5   # năm tương lai, số dạng chữ, âm, lẻ
    a.cell(r, 2, 'pe'); a['K%d' % r] = 4 * 7; r += 1
    r = 7; r = tu(b, r, 'PE02000000001', 'Tủ trùng PE', datetime.datetime(2018, 3, 4)); b.cell(r, 2, 'pe'); b['K%d' % r] = 4; b['G%d' % r] = 100
    wb.create_sheet('27.Phường ẩn').sheet_state = 'hidden'
    if sua: sua(wb)
    o = io.BytesIO(); wb.save(o); return o.getvalue()
NG = nguon_gia()
bb, mm = dmts.dung(MAU, NG); kk = dmts.chen(bb, NG, mm)
loai = {}
for c in mm['checks']: loai.setdefault(c['loai'], []).append(c)
nam = {t['ten'].split('\n')[0]: t['nam'] for t in mm['tus']}
T('năm: số 2015 → 2015; số seri 43831 → 2020; ISO "2020-05-01" → trống; "01/13/2020" → 2020 + báo sai định dạng; #N/A → trống',
  nam['Tủ: A/1'] == 2015 and nam['Tủ dài tên quá mức cho phép của Excel nhiều chữ'] == 2020 and nam['tủ b'] == '' and nam['Tủ dài tên quá mức cho phép của Excel nhiều chữ KHÁC'] == 2020 and nam['TỦ B'] == '' and 'Ngày lắp đặt sai định dạng' in loai, nam)
lech = so_sanh_cache(lo_tinh_lai(kk, 'gia'), mm)
T('các dạng năm: LibreOffice tính lại = giá trị ghi sẵn', not lech, lech[:6])
tn = mm['bieu']
T('tên sheet: bỏ ký tự cấm/xuống dòng, ≤31, không trùng (kể cả hoa/thường)', len(tn) == len({x.lower() for x in tn}) and all(len(x.encode('utf-16-le')) // 2 <= 31 and not re.search(r'[\[\]:*?/\\\n]', x) for x in tn), tn)
T('tủ chỉ ghi "PE" vẫn lập biểu; có mã mà thiếu tên → tồn tại, tiêu chí "không bỏ sót" KHÔNG', any('Tủ mới' in t['ten'] for t in mm['tus']) and 'Tủ thiếu tên (không lập biểu)' in loai and 'Dòng không thuộc tủ nào' in loai)
T('báo năm bất thường, số dạng chữ, số âm, số lẻ cột đếm', all(x in loai for x in ('Năm lắp đặt bất thường', 'Số lượng dạng chữ', 'Số âm', 'Số lẻ ở cột đếm')), list(loai))
T('báo trùng mã PE giữa 2 phường; báo sheet phường đang ẩn', len(loai.get('Trùng mã PE', [])) == 2 and 'Sheet phường đang ẩn' in loai)
tc = dict((x[0], x[1]) for x in dmts.tieu_chi(NG, kk, mm))
T('tiêu chí app: "Đủ tủ" KHÔNG (tủ thiếu tên), "Không trùng PE" KHÔNG', tc['Đủ tủ, mỗi tủ một biểu'] is False and tc['Không trùng mã PE'] is False, tc)
doi, sai = kiem_xml(kk, NG)
T('nguồn không có definedNames (openpyxl) → vẫn thêm lặp tiêu đề; XML hợp lệ', not sai and b'_xlnm.Print_Titles' in zipfile.ZipFile(io.BytesIO(kk)).read('xl/workbook.xml'))
# Id quan hệ không dạng rIdN
z = zipfile.ZipFile(io.BytesIO(NG)); o = io.BytesIO()
with zipfile.ZipFile(o, 'w') as zo:
    for p_ in z.namelist():
        x = z.read(p_)
        if p_ in ('xl/workbook.xml', 'xl/_rels/workbook.xml.rels'): x = re.sub(rb'rId(\d+)', rb'Rel_\1', x)
        zo.writestr(p_, x)
NG2 = o.getvalue(); k3 = dmts.chen(bb, NG2, mm)
w3 = openpyxl.load_workbook(io.BytesIO(k3))
T('Id quan hệ lạ (không dạng rIdN) → vẫn chèn được, mở lại đủ sheet', len(w3.sheetnames) == len(openpyxl.load_workbook(io.BytesIO(NG2)).sheetnames) + len(mm['names']))
def loi_(f):
    try: f(); return None
    except dmts.LoiDuLieu as e: return str(e)
    except Exception as e: return 'SẬP: %r' % e
T('file không phải xlsx → báo rõ', 'Không đọc được' in (loi_(lambda: dmts.dung(MAU, b'abc')) or ''))
T('file rỗng → báo rõ', 'Không đọc được' in (loi_(lambda: dmts.dung(b'', NG)) or ''))
wbm = openpyxl.load_workbook(io.BytesIO(MAU)); wbm.remove(wbm['Bảng giá ước tính']); o = io.BytesIO(); wbm.save(o)
T('mẫu thiếu sheet Bảng giá → báo rõ', 'thiếu sheet' in (loi_(lambda: dmts.dung(o.getvalue(), NG)) or ''))
wbm = openpyxl.load_workbook(io.BytesIO(MAU)); wbm['Danh muc tai san']['B51'] = 'x'; o = io.BytesIO(); wbm.save(o)
T('mẫu sai bố cục (B51) → dừng, báo rõ', 'bố cục' in (loi_(lambda: dmts.dung(o.getvalue(), NG)) or ''))
T('nguồn không có sheet phường → báo rõ', 'không có sheet phường' in (loi_(lambda: dmts.dung(MAU, nguon_gia(lambda w: [setattr(s, 'title', 'X' + s.title) for s in w.worksheets]))) or ''))
T('nguồn đổi cột (K2 không phải Đèn) → dừng, báo cột', 'cột "đèn"' in (loi_(lambda: dmts.dung(MAU, nguon_gia(lambda w: w['25.Phường A(QX)'].__setitem__('K2', 'Cột lạ')))) or ''))
T('chạy lại trên file đã chèn → báo trùng sheet, không sập', 'trùng tên' in (loi_(lambda: dmts.chen(bb, kk, mm)) or ''))
T('chọn phường không có → báo rõ', 'Không có sheet phường' in (loi_(lambda: dmts.dung(MAU, NG, sheets=['99.X'])) or ''))
bk, mk = dmts.dung(MAU, NG, co_gia=False)
T('không điền nguyên giá → không có sheet Bảng giá, cột L trống', 'Bảng giá ước tính' not in mk['names'] and all('L51' not in mk['cache'][t] for t in mk['bieu']))

shutil.rmtree(TMP, ignore_errors=True)
print('\nKết quả: %d/%d đạt' % (ok, n))
if loi: print('LỖI:\n- ' + '\n- '.join(loi)); sys.exit(1)
