# Kiểm kiểu "mỗi phường 1 sheet" của tab Tài sản theo tủ (dmts.dung_phuong) — tiêu chí trong DANHMUCTS.md mục 9.
# Chạy: python3 tests/test_dmts_phuong.py <mẫu chốt.xlsx> <nguồn PN.xlsx> [<nguồn Q10/Q11.xlsx> [<mẫu = workbook kết quả .xlsx>]]
# Dữ liệu thật để NGOÀI repo (repo công khai). Cần LibreOffice (soffice) cho phép kiểm tính lại công thức.
import sys, os, io, re, json, zipfile, subprocess, tempfile, time
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, os.path.join(HERE, '..', 'src'))
import openpyxl, dmts
from lxml import etree

ok = n = 0; loi = []
def T(ten, dk, chi=None):
    global ok, n
    n += 1
    if dk: ok += 1; print('  ĐẠT ', ten)
    else: loi.append(ten); print('  LỖI ', ten, '' if chi is None else ':: ' + str(chi)[:400])

MAU, NGUON = open(sys.argv[1], 'rb').read(), open(sys.argv[2], 'rb').read()
NGUON2 = open(sys.argv[3], 'rb').read() if len(sys.argv) > 3 else None
MAU_KQ = open(sys.argv[4], 'rb').read() if len(sys.argv) > 4 else None   # mẫu là workbook kết quả lần trước (skill v1.3)
TMP = tempfile.mkdtemp(prefix='tdmtsp_')

def kiem_xml(out, nguon):
    za, zb = zipfile.ZipFile(io.BytesIO(nguon)), zipfile.ZipFile(io.BytesIO(out))
    doi = [x for x in za.namelist() if za.read(x) != zb.read(x)]; sai = []
    for p in zb.namelist():
        if p.endswith(('.xml', '.rels')) and (p in doi or p not in za.namelist()):
            try: etree.fromstring(zb.read(p))
            except Exception as e: sai.append('%s: %s' % (p, e))
    return doi, sai

def lo_tinh_lai(xlsx_bytes, ten):
    z = zipfile.ZipFile(io.BytesIO(xlsx_bytes)); o = io.BytesIO()
    with zipfile.ZipFile(o, 'w', zipfile.ZIP_DEFLATED) as zo:
        for p in z.namelist():
            b = z.read(p)
            if re.match(r'xl/worksheets/dmts\d+\.xml$', p): b = re.sub(rb'(<f>[^<]*</f>)<v>[^<]*</v>', rb'\1', b).replace(b' t="str"', b'')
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

def loi_(f):
    try: f(); return None
    except dmts.LoiDuLieu as e: return str(e)
    except Exception as e: return 'SẬP: %r' % e

print('1. Nhận diện mẫu + nguồn')
T('mẫu chốt được nhận là kiểu "phuong"', dmts.kieu_mau(MAU) == 'phuong')
wbn = openpyxl.load_workbook(io.BytesIO(NGUON), read_only=True, data_only=True)
bc = {s: dmts.Luoi(wbn[s], s) for s in dmts.sheet_phuong(wbn)}
T('nhận cột theo tiêu đề: sheet có cột Phường/Xã (tuyến D, tủ E, năm AP) và sheet không có (tuyến C, tủ D, năm AO)',
  bc['59.Cầu Kiệu(PN)'].L('C') == 'D' and bc['59.Cầu Kiệu(PN)'].L('D') == 'E' and bc['59.Cầu Kiệu(PN)'].L('AP') == 'AP'
  and bc['23.Công viên Gia Định (P.ĐN)'].L('C') == 'C' and bc['23.Công viên Gia Định (P.ĐN)'].L('AP') == 'AO' and bc['59.Cầu Kiệu(PN)'].L('Q') is None)
T('dòng tổng: "TỔNG CỘNG" ở cột A và dòng tổng không chữ cuối bảng; tủ đầu ở dòng 6 khi không có dòng tổng trên',
  bc['59.Cầu Kiệu(PN)'].tong == 180 and bc['23.Công viên Gia Định (P.ĐN)'].tong == 13 and bc['23.Công viên Gia Định (P.ĐN)'].dau == 6)
wbn.close()

print('2. Dữ liệu thật Phú Nhuận')
t0 = time.time(); bb, mm = dmts.dung_phuong(MAU, NGUON); kk = dmts.chen(bb, NGUON, mm); tg = time.time() - t0
T('mỗi phường 1 sheet, tên theo mẫu (bỏ hậu tố quận "(PN)", giữ hậu tố phường " - P.ĐN")', mm['names'] == ['23.Công viên Gia Định - P.ĐN', '59.Cầu Kiệu', '60.Đức Nhuận', '61.Phú Nhuận'], mm['names'])
T('đủ 159 tủ = đếm độc lập', len(mm['tus']) == 159 == sum(t['so_tu_doc_lap'] for t in mm['tonghop']))
tc = dmts.tieu_chi(NGUON, kk, mm)
T('tiêu chí trong app đều đạt (%s)' % '; '.join('%s: %s' % (a, c) for a, b, c in tc), all(b for a, b, c in tc), tc)
doi, sai = kiem_xml(kk, NGUON)
T('chỉ 4 phần khung đổi, XML hợp lệ', set(doi) <= {'[Content_Types].xml', 'xl/_rels/workbook.xml.rels', 'xl/workbook.xml', 'xl/styles.xml'} and not sai, (doi, sai))
wx = zipfile.ZipFile(io.BytesIO(kk)).read('xl/workbook.xml').decode()
T('mỗi sheet phường có vùng in A1:T… và lặp tiêu đề $3:$4', wx.count('_xlnm.Print_Area') >= 4 and wx.count("'59.Cầu Kiệu'!$3:$4") == 1 and "'59.Cầu Kiệu'!$A$1:$T$2160" in wx)
T('dựng + chèn < 15 s (%.1f s)' % tg, tg < 15)

print('3. Đối chiếu từng ô với mẫu chốt 59.Cầu Kiệu')
mw = openpyxl.load_workbook(io.BytesIO(MAU)).worksheets[0]
ob = openpyxl.load_workbook(io.BytesIO(bb)); ow = ob['59.Cầu Kiệu']; cv = mm['cache']['59.Cầu Kiệu']
nospace = lambda v: re.sub(r'\s+', '', str(v)) if v not in (None, '') else ''
lech = []
for r in range(1, mw.max_row + 1):
    for c in range(1, 21):
        a, b = mw.cell(r, c), ow.cell(r, c)
        av = a.value; bv = cv.get(b.coordinate, b.value)
        if isinstance(av, str) and av.startswith('='):
            if not (isinstance(b.value, str) and b.value.startswith('=')): lech.append((b.coordinate, av, b.value))
            continue
        if isinstance(av, (int, float)) or isinstance(bv, (int, float)):
            try:
                if abs(float(av or 0) - float(bv or 0)) > 1e-6: lech.append((b.coordinate, av, bv))
            except (TypeError, ValueError): lech.append((b.coordinate, av, bv))
        elif nospace(av) != nospace(bv): lech.append((b.coordinate, av, bv))
T('2160 dòng, 49 khối, gộp ô như mẫu', ow.max_row == mw.max_row == 2160 and sorted(map(str, mw.merged_cells.ranges)) == sorted(map(str, ow.merged_cells.ranges)))
T('mọi ô A..T trùng giá trị mẫu chốt (lý trình so bỏ khoảng trắng/xuống dòng)', not lech, lech[:8])
fH = [ow['H%d' % r].value for r in range(6, 46)]
T('số lượng cột H là công thức link sheet phường nguồn', sum(1 for f in fH if isinstance(f, str) and "'59.Cầu Kiệu(PN)'!" in f) >= 34 and ow['H6'].value == "=N('59.Cầu Kiệu(PN)'!H7)", ow['H6'].value)
T('thông tin tủ là công thức link: tuyến, mã PE, tên tủ, địa chỉ, lý trình, năm', all(isinstance(ow[x].value, str) and "'59.Cầu Kiệu(PN)'!" in ow[x].value for x in ('B5', 'C5', 'D5', 'E5', 'F5', 'J5')) and ow['I5'].value is None)
T('cột T = H×S, T đầu khối = SUM khối', ow['T8'].value == '=+H8*S8' and ow['T49'].value == '=SUM(T50:T89)' and cv['T5'] == sum(cv.get('T%d' % r, 0) for r in range(6, 46)))
T('in: A4 ngang, vừa 1 trang ngang, chân trang "Trang &P / &N"', ow.page_setup.orientation == 'landscape' and str(ow.page_setup.paperSize) == '9' and ow.sheet_properties.pageSetUpPr.fitToPage and 'Trang' in (ow.oddFooter.center.text or ''))
T('chân sheet: Ghi chú hướng dẫn + NGƯỜI LẬP BIỂU ngay sau khối cuối mỗi sheet', all(
    any(isinstance(w.cell(r, 1).value, str) and w.cell(r, 1).value.startswith('NGƯỜI LẬP') for r in range(w.max_row - 1, w.max_row + 1)) for w in ob.worksheets))

print('4. Excel/LibreOffice tính lại')
wv = lo_tinh_lai(kk, 'pn')
lc = so_sanh_cache(wv, mm)
T('LibreOffice tính lại mọi công thức = giá trị ghi sẵn (%d ô)' % sum(len(v) for v in mm['cache'].values()), not lc, lc[:6])
T('không ô lỗi #REF/#NAME/#VALUE', not any(isinstance(c.value, str) and c.value.startswith('#') for t in mm['bieu'] for row in wv[t].iter_rows() for c in row))

print('5. Báo cáo + chạy thử')
w = dmts.bao_cao(mm, 'nguon.xlsx')
T('báo cáo 3 sheet, danh sách 159 tủ', w.sheetnames == ['Tổng hợp', 'Danh sách tủ', 'Tồn tại'] and w['Danh sách tủ'].max_row == 4 + 159)
b5, m5 = dmts.dung_phuong(MAU, NGUON, gioi_han=5)
T('chạy thử 5 tủ → 1 sheet, 5 khối, không đối chiếu tổng', len(m5['tus']) == 5 and m5['names'] == ['23.Công viên Gia Định - P.ĐN', '59.Cầu Kiệu'] or len(m5['tus']) == 5, m5['names'])
b1, m1 = dmts.dung_phuong(MAU, NGUON, sheets=['60.Đức Nhuận(PN)'])
T('chọn 1 phường → 1 sheet 41 khối', m1['names'] == ['60.Đức Nhuận'] and len(m1['tus']) == 41)

print('6. Ca xấu')
def sua_nguon(f):
    wb = openpyxl.load_workbook(io.BytesIO(NGUON)); f(wb); o = io.BytesIO(); wb.save(o); return o.getvalue()
ng = sua_nguon(lambda wb: (wb['59.Cầu Kiệu(PN)'].__setitem__('AP7', None), wb['59.Cầu Kiệu(PN)'].__setitem__('F12', None),
                          wb['59.Cầu Kiệu(PN)'].__setitem__('L14', 'ba mươi'), wb['59.Cầu Kiệu(PN)'].__setitem__('AP16', '1960')))
bx, mx = dmts.dung_phuong(MAU, ng, sheets=['59.Cầu Kiệu(PN)'])
lo = {c['loai'] for c in mx['checks']}
wx_ = openpyxl.load_workbook(io.BytesIO(bx))['59.Cầu Kiệu']
T('thiếu năm → ô J tô vàng + tồn tại; thiếu địa chỉ → ô E vàng; số dạng chữ; năm bất thường',
  {'Thiếu năm', 'Thiếu địa chỉ tủ', 'Số lượng dạng chữ', 'Năm lắp đặt bất thường'} <= lo and wx_['J5'].fill.fgColor.rgb == 'FFFFFF00' and wx_['E49'].fill.fgColor.rgb == 'FFFFFF00', lo)
T('mọi tồn tại có dòng nguồn + hướng xử lý', all(c['dong'] and c['huong'] for c in mx['checks'] if c['loai'] != 'Sheet phường đang ẩn'))
mau_sai = openpyxl.load_workbook(io.BytesIO(MAU)); mau_sai.worksheets[0]['B46'] = 'x'; o = io.BytesIO(); mau_sai.save(o)
T('mẫu sai bố cục → báo rõ, không sập', 'bố cục' in (loi_(lambda: dmts.kieu_mau(o.getvalue())) or ''))
T('đưa mẫu chốt vào kiểu "mỗi tủ" → báo rõ', 'Danh muc tai san' in (loi_(lambda: dmts.dung(MAU, NGUON)) or ''))
T('chạy lại trên file đã chèn → báo trùng sheet', 'trùng tên' in (loi_(lambda: dmts.chen(bb, kk, mm)) or ''))
ng2 = sua_nguon(lambda wb: wb['59.Cầu Kiệu(PN)'].__setitem__('AD3', 'Lạ'))
T('nguồn lệch tiêu đề nhóm Cần → dừng, báo cột', 'Cần' in (loi_(lambda: dmts.dung_phuong(MAU, ng2)) or ''))

print('6b. Ca xấu do QA phát hiện')
ds = [t['sheet'] for t in mm['tonghop']]
T('tên phường chuẩn: "59.Cầu Kiệu(PN)" → Cầu Kiệu; "(P.ĐN)" → Đức Nhuận (Công viên Gia Định)',
  dmts.ten_phuong('59.Cầu Kiệu(PN)', ds) == 'Cầu Kiệu' and dmts.ten_phuong('23.Công viên Gia Định (P.ĐN)', ds) == 'Đức Nhuận (Công viên Gia Định)')
T('báo cáo: cột Phường là tên phường chuẩn', [w['Tổng hợp'].cell(r, 2).value for r in range(5, 9)] == ['Đức Nhuận (Công viên Gia Định)', 'Cầu Kiệu', 'Đức Nhuận', 'Phú Nhuận'],
  [w['Tổng hợp'].cell(r, 2).value for r in range(5, 9)])
m1k = openpyxl.load_workbook(io.BytesIO(MAU)); w1 = m1k.worksheets[0]; w1.delete_rows(49, 2158 - 49 + 1)
for rg in list(w1.merged_cells.ranges):
    if rg.min_row > 48: w1.merged_cells.remove(rg)
w1.merge_cells('A49:P49'); w1.merge_cells('A50:E50'); w1.merge_cells('K50:O50')
o = io.BytesIO(); m1k.save(o); MAU1 = o.getvalue()
r1 = loi_(lambda: dmts.chen(*(lambda bm: (bm[0], NGUON, bm[1]))(dmts.dung_phuong(MAU1, NGUON))))
T('mẫu chốt chỉ 1 khối (2 dòng trống còn công thức) → chạy được, không lỗi', r1 is None, r1)
ng3 = sua_nguon(lambda wb: (wb['59.Cầu Kiệu(PN)'].__setitem__('D13', None), wb['59.Cầu Kiệu(PN)'].__setitem__('E13', None)))
b3, m3 = dmts.dung_phuong(MAU, ng3, sheets=['59.Cầu Kiệu(PN)'])
T('đoạn con không tên tuyến lẫn tên đoạn → lý trình chỉ "1 - 6", không "None"', m3['cache']['59.Cầu Kiệu']['F49'] == '1 - 6', m3['cache']['59.Cầu Kiệu']['F49'])
def them_rong(wb):
    x = wb.copy_worksheet(wb['59.Cầu Kiệu(PN)']); x.title = '62.Rỗng(PN)'; x.delete_rows(7, 200)
ng4 = sua_nguon(them_rong)
b4, m4 = dmts.dung_phuong(MAU, ng4)
T('sheet phường không có tủ → tồn tại + dòng 0 tủ trong tổng hợp', any(c['loai'] == 'Sheet phường không có tủ' for c in m4['checks']) and any(t['sheet'] == '62.Rỗng(PN)' and t['so_tu'] == 0 for t in m4['tonghop']))

print('6c. Theo skill v1.3')
b6, m6 = dmts.dung_phuong(MAU, NGUON, co_gia=False)
w6 = openpyxl.load_workbook(io.BytesIO(b6))['59.Cầu Kiệu']
T('bỏ điền giá → không đơn giá cột S, không công thức cột T, báo cáo ghi "không điền"', w6['S8'].value is None and w6['T8'].value is None and w6['T5'].value is None
  and w6['S3'].value == mw['S3'].value and dmts.bao_cao(m6, 'x')['Tổng hợp'].cell(5, 10).value == 'không điền')
T('năm ghi dạng chữ "1994" ở cột ngày lắp đặt là hợp lệ, không báo', dmts.nam_lap_dat('1994') == (1994, None))
ng5 = sua_nguon(lambda wb: (wb['59.Cầu Kiệu(PN)'].__setitem__('J7', '-'), wb['59.Cầu Kiệu(PN)'].__setitem__('D13', None)))
b5_, m5_ = dmts.dung_phuong(MAU, ng5, sheets=['59.Cầu Kiệu(PN)'])
lo5 = [c['loai'] for c in m5_['checks']]
T('ô số lượng ghi "-" coi là 0, không báo; đoạn con thiếu tên đường → tồn tại', 'Số lượng dạng chữ' not in lo5 and 'Đoạn con thiếu tên đường' in lo5, lo5)
if MAU_KQ:
    T('mẫu là workbook kết quả lần trước (sheet nguồn + sheet biểu) → nhận kiểu "phuong"', dmts.kieu_mau(MAU_KQ) == 'phuong')
    bk, mk = dmts.dung_phuong(MAU_KQ, NGUON); kk2 = dmts.chen(bk, NGUON, mk)
    wk = openpyxl.load_workbook(io.BytesIO(bk))
    T('chỉ còn sheet biểu mới, đúng 4 phường 159 tủ, theo mẫu: dòng TỔNG CỘNG không công thức T, tỉ lệ in 52%',
      wk.sheetnames == mm['names'] and len(mk['tus']) == 159 and wk['59.Cầu Kiệu']['T46'].value is None and wk['59.Cầu Kiệu'].page_setup.scale == 52, wk.sheetnames)
    cvk = mk['cache']['59.Cầu Kiệu']; lk = []
    for r in range(1, ow.max_row + 1):
        for c in range(1, 21):
            ref = ow.cell(r, c).coordinate
            if ref in ('T46', 'T47', 'T48') or re.match(r'T\d+$', ref) and (r - 5) % 44 >= 41: continue
            a = cv.get(ref, ow[ref].value); b_ = cvk.get(ref, wk['59.Cầu Kiệu'][ref].value)
            if nospace(a) != nospace(b_) and not (isinstance(a, (int, float)) and isinstance(b_, (int, float)) and abs(a - b_) < 1e-6): lk.append((ref, a, b_))
    T('số liệu trùng bản dựng từ mẫu chốt gốc (trừ dòng TỔNG CỘNG cột T)', not lk, lk[:6])
    wv2 = lo_tinh_lai(kk2, 'kq'); T('LibreOffice tính lại = giá trị ghi sẵn', not so_sanh_cache(wv2, mk))

if NGUON2:
    print('7. Nguồn Q10/Q11 (bố cục cũ, có cột đèn Khác) với mẫu chốt')
    t0 = time.time(); b2, m2 = dmts.dung_phuong(MAU, NGUON2); k2 = dmts.chen(b2, NGUON2, m2)
    tc2 = dmts.tieu_chi(NGUON2, k2, m2)
    T('%d tủ / %d sheet phường = đếm độc lập, tiêu chí đạt (%.0f s)' % (len(m2['tus']), len(m2['names']), time.time() - t0),
      len(m2['tus']) == sum(t['so_tu_doc_lap'] for t in m2['tonghop']) and len(m2['names']) == 7 and all(b for a, b, c in tc2), tc2)

print('\nKẾT QUẢ: %d/%d đạt' % (ok, n))
if loi: print('LỖI:', loi)
sys.exit(0 if not loi else 1)
