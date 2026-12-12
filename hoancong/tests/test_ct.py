# -*- coding: utf-8 -*-
"""Kiem thu tab Cong trinh (ho so hoan thanh cong trinh): truong, mau khoi, dung Excel/PDF, nhap du toan, du lieu.
Chay: python3 tests/test_ct.py [file du toan that .xlsx/.xls ...]   (du lieu that de NGOAI repo)"""
import copy, io, json, os, re, subprocess, sys, tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, '..', 'src'); sys.path.insert(0, SRC)
FONTS = os.path.join(HERE, '..', 'fonts')
ok = fail = 0


def T(ten, dk, chi=''):
    global ok, fail
    if dk: ok += 1; print('  ĐẠT ', ten)
    else: fail += 1; print('  LỖI ', ten, chi)


import openpyxl
import ct_truong as TR, ct_model as M, ct_dung as D, ct_dutoan as DT


def mau_ct():
    d = M.moi('Thay thế đèn HPS bằng đèn LED tuyến Trần Hưng Đạo')
    d['cong_trinh'].update(dia_diem='Phường Cầu Ông Lãnh, TP. Hồ Chí Minh', qd_duyet='1234/QĐ-TTQLGT ngày 15/3/2026',
                           ngay_khoi_cong='2026-09-01', ngay_hoan_thanh='2026-11-20', ngay_nt_hoan_thanh='2026-11-28')
    d['hop_dong'].update(so='15/2026/HĐXD', ngay='2026-08-20', gia_tri=1234567890)
    b = d['ben']
    b['chu_dau_tu'].update(ten='Trung tâm Quản lý Giao thông và Hạ tầng kỹ thuật TP.HCM', dai_dien='Nguyễn Văn A', chuc_vu='Phó Giám đốc')
    b['giam_sat'].update(ten='Công ty CP Tư vấn Xây dựng B', dai_dien='Trần Văn B', chuc_vu='Giám đốc', nguoi_nt='Lê Văn C', chuc_vu_nt='Kỹ sư giám sát', giam_sat_truong='Đỗ Văn H')
    b['thi_cong'].update(ten='Công ty CP Chiếu sáng Công cộng TP.HCM', dai_dien='Mai Vũ Lâm', chuc_vu='Giám đốc', nguoi_nt='Trương Văn K', chuc_vu_nt='Cán bộ kỹ thuật', chi_huy_truong='Phạm Văn D', nguoi_lap='Võ Văn E')
    b['thiet_ke'].update(ten='Công ty TNHH Thiết kế F', dai_dien='Nguyễn Văn F', chuc_vu='Giám đốc', chu_nhiem_tk='Lý Văn M')
    b['quan_ly'].update(ten='Phòng Quản lý chiếu sáng', dai_dien='Hồ Văn G', chuc_vu='Trưởng phòng')
    d['kl'] = [{'id': 'n1', 'nhom': True, 'stt': 'I', 'noi_dung': 'PHẦN THÁO DỠ'},
               {'id': 'k1', 'stt': '1', 'noi_dung': 'Tháo dỡ bộ đèn HPS 150W', 'dv': 'bộ', 'kl_tk': 40, 'kl_tt': 40},
               {'id': 'k2', 'stt': '2', 'noi_dung': 'Lắp đặt bộ đèn LED 100W', 'dv': 'bộ', 'kl_tk': 40, 'kl_tt': 41},
               {'id': 'k3', 'stt': '3', 'noi_dung': 'Kéo rải cáp CXV 2x6mm² luồn ống', 'dv': 'm', 'kl_tk': 320.5, 'kl_tt': 318}]
    d['dot'] = [{'id': 'd1', 'ngay': '2026-10-05', 'ten_cong_viec': 'Tháo dỡ HPS, lắp LED đoạn 1', 'dia_diem': 'Trụ 1 – 20', 'gio_bat_dau': '8 giờ', 'gio_ket_thuc': '10 giờ',
                 'ket_luan': 'Chấp nhận nghiệm thu.', 'dong': {'k1': 20, 'k2': 20}},
                {'id': 'd2', 'ngay': '2026-11-10', 'ten_cong_viec': 'Đoạn 2 và kéo rải cáp', 'dia_diem': 'Trụ 21 – 41', 'gio_bat_dau': '8 giờ', 'gio_ket_thuc': '11 giờ',
                 'khuat_lap': True, 'ket_luan': 'Chấp nhận nghiệm thu.', 'dong': {'k1': 20, 'k2': 21, 'k3': 318}}]
    d['vat_lieu'] = [{'id': 'l1', 'ngay': '2026-09-25', 'ten': 'Đèn LED 100W và cáp', 'dia_diem': 'Kho công trường', 'ket_luan': 'Đạt yêu cầu.',
                      'dong': [{'ten': 'Đèn LED 100W IP66', 'xuat_xu': 'Việt Nam', 'dv': 'bộ', 'kl': 41, 'seri': 'LED-001→041'}]}]
    d['thay_doi'] = [{'noi_dung': 'Tăng 01 bộ đèn tại trụ 41', 'ly_do': 'Bổ sung điểm tối', 'van_ban': 'VB 55/TTQLGT'}]
    d['dot'][0].update(so_de_nghi='12/ĐN-CS', ngay_de_nghi='2026-10-03')
    d['ht'].update(doi_tuong='Hệ thống chiếu sáng tuyến Trần Hưng Đạo: 41 bộ đèn LED 100W, 318 m cáp',
                   dk_c='Đạt — Biên bản đo điện trở tiếp địa số 05/BB ngày 15/11/2026; Biên bản đóng điện vận hành thử ngày 20/11/2026',
                   dk_d='Đạt — thi công bảo đảm vệ sinh môi trường, an toàn giao thông theo giấy phép thi công số 88/GP',
                   pccc='Công trình không thuộc danh mục phải thẩm định thiết kế về phòng cháy và chữa cháy theo quy định hiện hành')
    d['danh_muc']['I.7']['ly_do'] = 'Thuộc trường hợp miễn giấy phép xây dựng'
    d['ban_ve'] = [{'so_hieu': 'HC-01', 'ten': 'Mặt bằng bố trí đèn hoàn công', 'ghi_chu': ''}]
    return d


def chu_sheet(ws):
    return '\n'.join(str(c.value) for row in ws.iter_rows() for c in row if c.value is not None)


print('1. Trường dữ liệu')
ctx = {'a': {'b': 'X', 'ngay': '2026-12-05', 'tien': 1234567, 'so': 1234.5, 'rong': ''}}
T('thay đường dẫn lồng nhau', TR.thay('Tên: {a.b}', ctx) == 'Tên: X')
T('lọc ngày, ngày dài', TR.thay('{a.ngay|ngay} – {a.ngay|ngay_dai}', ctx) == '05/12/2026 – ngày 5 tháng 12 năm 2026')
T('lọc tiền, số VN', TR.thay('{a.tien|tien}đ; {a.so|so_vn}', ctx) == '1.234.567đ; 1.234,5')
T('bằng chữ (34 → ba mươi tư, 105 → lẻ năm, 21 → mốt)', TR.bang_chu(1234567) == 'Một triệu hai trăm ba mươi tư nghìn năm trăm sáu mươi bảy đồng' and TR.bang_chu(105) == 'Một trăm lẻ năm đồng' and TR.bang_chu(21) == 'Hai mươi mốt đồng', (TR.bang_chu(1234567), TR.bang_chu(105)))
th = []
T('trường trống → dòng chấm + báo thiếu (tên trường, nơi dùng)', TR.thay('X {a.rong} {a.khong_co}', ctx, th, 'BB1') == 'X %s %s' % (TR.CHAM, TR.CHAM) and th == [('a.rong', 'BB1'), ('a.khong_co', 'BB1')], th)
th = []
T('trường tùy chọn |tuy: trống thì bỏ, không báo', TR.thay('A{a.rong|tuy}B', ctx, th) == 'AB' and th == [])
T('{{ }} là dấu ngoặc thật', TR.thay('{{a.b}}', ctx) == '{a.b}')

print('2. Mẫu khối (ct_mau.json) và danh mục')
MAU = json.load(open(os.path.join(SRC, 'ct_mau.json'), encoding='utf-8'))
DM = json.load(open(os.path.join(SRC, 'ct_danhmuc.json'), encoding='utf-8'))
T('PL VII đủ 31 mục (10 + 5 + 16), PL X đủ 11 mục', [len(n['muc']) for n in DM['pl7']] == [10, 5, 16] and len(DM['pl10']) == 11)
ids = set()
hop_le = True
for m in MAU['mau']:
    for k in m['khoi']:
        if k['loai'] not in ('quoc_hieu', 'tieu_de', 'doan', 'danh_sach', 'thanh_phan', 'bang', 'chu_ky', 'khung_ten'): hop_le = False
        if (m['id'], k['id']) in ids: hop_le = False
        ids.add((m['id'], k['id']))
T('mọi khối có loại hợp lệ, id không trùng trong biểu mẫu', hop_le)
T('mọi mẫu có version', all(isinstance(m.get('version'), int) for m in MAU['mau']))
from xuat_pdf import TTF
ttf = TTF(open(os.path.join(FONTS, 'LiberationSerif-Regular.ttf'), 'rb').read(), 'x')
chu_mau = json.dumps(MAU, ensure_ascii=False) + json.dumps(DM, ensure_ascii=False)
thieu_glyph = sorted({ch for ch in chu_mau if ord(ch) > 32 and not ttf.cmap.get(ord(ch))})
T('mọi ký tự trong mẫu có trong font Liberation Serif', not thieu_glyph, thieu_glyph)
T('lời văn danh mục đã đối chiếu bản NĐ 207 có chữ ký (nguyen_van=true); tên nhóm III đúng bản gốc', DM['nguyen_van'] is True and DM['pl7'][2]['ten_nhom'] == 'HỒ SƠ QUẢN LÝ THI CÔNG XÂY DỰNG CÔNG TRÌNH')
T('nguyên văn mục III.14, X.10 khớp bản gốc', [m for m in DM['pl7'][2]['muc'] if m['so'] == 'III.14'][0]['ten'] == 'Văn bản thông báo của cơ quan có thẩm quyền quy định tại khoản 4 Điều 57 Luật Xây dựng số 135/2025/QH15 (nếu có)')

print('3. Dựng hồ sơ')
d = mau_ct()
kt = D.kiem_tra(d)
T('đủ thông tin → không lỗi, không thiếu trường', not kt['loi'] and not kt['thieu'], kt)
with tempfile.TemporaryDirectory() as td:
    f = os.path.join(td, 'ct.xlsx'); R = D.dung(d, f); wb = openpyxl.load_workbook(f)
    T('đủ biểu mẫu theo danh mục (+ mỗi đợt 2 sheet, mỗi lô 1 sheet)', set(['BIA', 'D01-DeNghi', 'D01-BBNT', 'D02-DeNghi', 'D02-BBNT', 'VL01-BBNT-VatLieu']) <= set(wb.sheetnames) and len(wb.sheetnames) == 14, wb.sheetnames)
    T('tên sheet ≤ 31 ký tự, không ký tự cấm', all(len(s) <= 31 and not re.search(r'[\[\]:*?/\\]', s) for s in wb.sheetnames))
    T('không còn {…} chưa thay', not any(re.search(r'\{[a-z_.|]+\}', chu_sheet(ws)) for ws in wb.worksheets))
    T('không ô nào là công thức (chữ người dùng ép chuỗi)', not any(isinstance(c.value, str) and c.value.startswith('=') for ws in wb.worksheets for row in ws.iter_rows() for c in row))
    ht = chu_sheet(wb['06-bb_nt_hoan_thanh'])
    # Danh sach kiem lap tu noi dung bat buoc Dieu 24.5 (a–i), doc tren FILE XUAT
    # nguyen van khoan 5 Dieu 24 ND 207 (a–i)
    k24 = {'a': 'Tên hạng mục công trình, công trình xây dựng được nghiệm thu', 'b': 'Thời gian nghiệm thu', 'b2': 'Địa điểm nghiệm thu', 'c': 'Thành phần ký biên bản nghiệm thu',
           'd': 'đáp ứng các điều kiện nghiệm thu', 'd2': 'so với yêu cầu thiết kế, chỉ dẫn kỹ thuật và các yêu cầu khác của hợp đồng xây dựng',
           'đ': 'theo thiết kế đã được thẩm định về phòng cháy và chữa cháy', 'e': 'Kết luận nghiệm thu', 'g': 'Thời điểm tính bảo hành', 'g2': 'thời gian bảo hành',
           'h': 'ĐẠI DIỆN CHỦ ĐẦU TƯ', 'h2': 'đóng dấu', 'i': 'Phụ lục kèm theo'}
    thieu24 = [k for k, v in k24.items() if v not in ht]
    T('BB nghiệm thu hoàn thành đủ nội dung bắt buộc Điều 24.5 (đọc trên file xuất)', not thieu24, thieu24)
    T('người ký Điều 24.6: chủ đầu tư, giám sát (+ giám sát trưởng), thi công (+ chỉ huy trưởng), thiết kế (+ chủ nhiệm thiết kế)', all(('ĐẠI DIỆN ' + x) in ht for x in ('CHỦ ĐẦU TƯ', 'TƯ VẤN GIÁM SÁT', 'NHÀ THẦU THI CÔNG', 'NHÀ THẦU THIẾT KẾ')) and all(x in ht for x in ('Đỗ Văn H', 'Phạm Văn D', 'Lý Văn M', 'Giám sát trưởng', 'Chỉ huy trưởng', 'Chủ nhiệm thiết kế')))
    nt = chu_sheet(wb['D02-BBNT'])
    k22 = ['Tên công việc được nghiệm thu', 'Thời gian nghiệm thu', 'Địa điểm nghiệm thu', 'Thành phần ký biên bản nghiệm thu', 'Căn cứ nghiệm thu', 'Kết luận nghiệm thu',
           'Phụ lục', 'Người trực tiếp giám sát thi công xây dựng', 'Người trực tiếp phụ trách kỹ thuật thi công', 'Lê Văn C', 'Trương Văn K', 'chức vụ']
    T('BB nghiệm thu công việc đủ nội dung khoản 4, người ký khoản 5 Điều 22 (đọc trên file xuất)', all(x in nt for x in k22), [x for x in k22 if x not in nt])
    T('đợt khuất lấp ghi "nghiệm thu trước khi lấp"', 'trước khi lấp' in nt and 'trước khi lấp' not in chu_sheet(wb['D01-BBNT']))
    vl = chu_sheet(wb['VL01-BBNT-VatLieu'])
    T('BB vật liệu đầu vào đủ nội dung Điều 14.6 (tên/chủng loại, khối lượng, sê-ri, thời gian, địa điểm, thành phần ký, kết luận, yêu cầu khác, ký)', all(x in vl for x in ('Tên, chủng loại', 'Khối lượng', 'sê-ri', 'Thời gian nghiệm thu', 'Địa điểm', 'Thành phần ký', 'Kết luận', 'Các yêu cầu khác', 'ĐẠI DIỆN')))
    ft = {ws.title: ws.oddFooter.left.text or '' for ws in wb.worksheets}
    T('chân trang: mẫu tự soạn ghi "Mẫu tham khảo"; mẫu phụ lục ghi đúng phụ lục; không mẫu nào ghi "Mẫu số"',
      ft['D01-BBNT'].startswith('Mẫu tham khảo') and ft['02-danh_muc'].startswith('Phụ lục VII') and ft['03-danh_muc_ql'].startswith('Phụ lục X') and not any('Mẫu số' in v for v in ft.values()), ft)
    dm_chu = chu_sheet(wb['02-danh_muc'])
    T('danh mục: đủ 31 mục PL VII, có nhóm I/II/III; mục không áp dụng ghi lý do', all(('%s' % m['so']) in dm_chu for n in DM['pl7'] for m in n['muc']) and 'Không áp dụng: Không thuộc diện kiểm tra' in dm_chu)
    kl = wb['04-bang_kl']; vals = [c.value for row in kl.iter_rows() for c in row]
    T('bảng khối lượng: chênh lệch = thực tế − thiết kế (1 và −2,5)', 1 in vals and -2.5 in vals)
    # dot bien: bo khoi khoa -> test phai bat
    d2 = mau_ct(); MAU2 = copy.deepcopy(MAU)
    for m in MAU2['mau']:
        if m['id'] == 'bb_nt_hoan_thanh': m['khoi'] = [k for k in m['khoi'] if k['id'] != 'dd']
    import ct_model
    goc_doc = ct_model.doc_json
    ct_model.doc_json = lambda t: MAU2 if t == 'ct_mau.json' else goc_doc(t)
    f2 = os.path.join(td, 'db.xlsx'); D.dung(d2, f2); ct_model.doc_json = goc_doc
    ht2 = chu_sheet(openpyxl.load_workbook(f2)['06-bb_nt_hoan_thanh'])
    T('đột biến: xoá khối PCCC (Điều 24.5.đ) → kiểm nội dung phát hiện thiếu', k24['đ'] not in ht2)
    # Excel + PDF
    import dinhdang_in, xuat_pdf
    fi = os.path.join(td, 'in.xlsx'); dinhdang_in.fmt(f, fi)
    q = subprocess.run(['soffice', '--headless', '--convert-to', 'csv', '--outdir', td, fi], capture_output=True, text=True, timeout=120)
    T('Excel mở được bằng LibreOffice', q.returncode == 0)
    fp = os.path.join(td, 'ct.pdf'); X = xuat_pdf.xuat(fi, fp, FONTS, log=lambda *a: None)
    import pdfplumber
    pp = pdfplumber.open(fp); txt = '\n'.join(p.extract_text() or '' for p in pp.pages)
    T('PDF: đủ trang mọi sheet, tiếng Việt đủ dấu, có "Trang x / y"', len(pp.pages) >= 14 and 'NGHIỆM THU HOÀN THÀNH' in txt and 'Đối tượng nghiệm thu' in txt and re.search(r'Trang \d+ / \d+', txt), len(pp.pages))
    T('PDF: không có ô số tràn "###"', '###' not in txt)
    T('PDF: không ô bị cắt chữ (không cảnh báo)', not [c for c in X['canh_bao'] if 'cắt' in c], X['canh_bao'][:3])
    # khoi ky nam tron 1 trang (BB hoan thanh)
    tr_ky = [i for i, p in enumerate(pp.pages) if 'Nguyễn Văn F' in (p.extract_text() or '')]
    T('khối ký nằm trọn một trang (tiêu đề ký và tên người ký cùng trang)', tr_ky and 'NHÀ THẦU THIẾT KẾ' in (pp.pages[tr_ky[-1]].extract_text() or '').replace('\n', ' ').replace('NHÀ\nTHẦU', 'NHÀ THẦU') or 'THIẾT KẾ' in (pp.pages[tr_ky[-1]].extract_text() or ''), tr_ky)

    kt_chu = chu_sheet(wb['08-khung_ten_hc'])
    T('khung tên bản vẽ hoàn công đúng Mẫu dấu 1 PL IIb (tên nhà thầu, BẢN VẼ HOÀN CÔNG, 3 ô ký đúng chữ)', all(x in kt_chu for x in ('CÔNG TY CP CHIẾU SÁNG', 'BẢN VẼ HOÀN CÔNG', 'Người lập\n(Ghi rõ họ tên, chức vụ, chữ ký)', 'Chỉ huy trưởng công trình hoặc giám đốc dự án\n(Ghi rõ họ tên, chữ ký)', 'Tư vấn giám sát trưởng\n(Ghi rõ họ tên, chức vụ, chữ ký)')), kt_chu[:300])

print('3b. Chốt 2 nghiệp vụ')
d = mau_ct()
with tempfile.TemporaryDirectory() as td:
    f = os.path.join(td, 'ct.xlsx'); D.dung(d, f); wb = openpyxl.load_workbook(f)
    b1, dn1, vl = chu_sheet(wb['D01-BBNT']), chu_sheet(wb['D01-DeNghi']), chu_sheet(wb['VL01-BBNT-VatLieu'])
    T('ngày đầu BB đợt = ngày nghiệm thu đợt; BB vật liệu = ngày lô (không lấy ngày nghiệm thu hoàn thành)', 'ngày 5 tháng 10 năm 2026' in b1.split('BIÊN BẢN')[0] and 'ngày 25 tháng 9 năm 2026' in vl.split('BIÊN BẢN')[0])
    T('văn bản đề nghị: số riêng, ngày đề nghị, kính gửi chủ đầu tư + giám sát, có Nơi nhận', 'Số: 12/ĐN-CS' in dn1 and 'ngày 3 tháng 10 năm 2026' in dn1 and 'Trung tâm Quản lý Giao thông' in dn1.split('Công trình:')[0] and 'Nơi nhận' in dn1)
    T('văn bản đề nghị đợt chưa có số → "……/ĐNNT", không trùng số BB', 'ĐNNT' in chu_sheet(wb['D02-DeNghi']))
    T('BB công việc: căn cứ có văn bản đề nghị (số, ngày), BB vật liệu, nhật ký thi công', all(x in b1 for x in ('Văn bản đề nghị nghiệm thu số 12/ĐN-CS ngày 03/10/2026', 'biên bản nghiệm thu vật liệu', 'Nhật ký thi công')))
    cc = chu_sheet(wb['06-bb_nt_hoan_thanh'])
    T('căn cứ: trích yếu NĐ 207 đúng; dòng QĐ không lặp "số Quyết định số"', 'quy định chi tiết một số điều của Luật Xây dựng về quản lý chất lượng' in cc and 'số Quyết định số' not in cc and 'Quyết định số 1234/QĐ-TTQLGT' in cc)
    T('BB hoàn thành: đủ 4 điều kiện a–d khoản 1 Điều 24, điều kiện b tự tóm tắt các đợt', all(x in cc for x in ('a) Các công việc xây dựng đã được thi công đầy đủ', 'b) Công tác nghiệm thu công việc xây dựng', 'c) Kết quả thí nghiệm', 'd) Tuân thủ các quy định của pháp luật về phòng cháy')) and 'Đã nghiệm thu 2 công việc' in cc)
    T('câu PCCC không còn "thẩm duyệt", "an toàn điện"', 'thẩm duyệt' not in cc and 'an toàn điện' not in cc)
    T('bảng KL có chủ đầu tư ký', 'ĐẠI DIỆN CHỦ ĐẦU TƯ' in chu_sheet(wb['04-bang_kl']))
    T('không có tồn tại → không xuất phụ lục tồn tại; danh mục III.12 ghi "Không áp dụng"', not any('ton_tai' in x for x in wb.sheetnames) and 'Không áp dụng: Không có tồn tại' in chu_sheet(wb['02-danh_muc']))
    T('có danh mục bản vẽ hoàn công; danh mục PL VII có cột "Bản điện tử"', any('danh_muc_bv' in x for x in wb.sheetnames) and 'Bản điện tử' in chu_sheet(wb['02-danh_muc']))
    T('PL X / bàn giao: mặc định bản sao', 'Bản sao' in chu_sheet(wb['03-danh_muc_ql']))
d = mau_ct(); d['thay_doi'] = []
T('không có thay đổi thiết kế → không lập danh mục thay đổi', 'thay_doi_tk' not in D.bieu_mau_can_lap(d))
d = mau_ct(); d['ben']['thi_cong']['chuc_vu_nt'] = ''
T('ô chức vụ người ký trống → lỗi chặn tạo', any('Người ký' in x for x in D.kiem_tra(d)['loi']))
d = mau_ct(); d['ton_tai'] = [{'noi_dung': 'Đèn trụ 5 chưa sáng', 'don_vi': 'Nhà thầu', 'thoi_han': ''}]
L = D.kiem_tra(d)['loi']
T('có tồn tại → bắt buộc "có điều kiện" + thời hạn khắc phục (lỗi); phạm vi sử dụng "nếu có" (cảnh báo)', sum('tồn tại' in x for x in L) == 2 and any('phạm vi sử dụng' in x for x in D.kiem_tra(d)['canh_bao']), L)
d['ton_tai'][0]['thoi_han'] = '15/12/2026'; d['ht']['pham_vi'] = 'toàn tuyến, trừ trụ 5'; d['ht']['ket_luan'] = 'Chấp nhận nghiệm thu có điều kiện hoàn thành công trình để đưa vào sử dụng.'
with tempfile.TemporaryDirectory() as td:
    f = os.path.join(td, 'x.xlsx'); D.dung(d, f); wb = openpyxl.load_workbook(f); cc = chu_sheet([wb[x] for x in wb.sheetnames if 'hoan_thanh' in x][0])
    T('tồn tại đủ → hết lỗi, kết luận ghi phạm vi sử dụng + phụ lục tồn tại', not D.kiem_tra(d)['loi'] and 'giới hạn phạm vi sử dụng công trình: toàn tuyến, trừ trụ 5' in cc and any('ton_tai' in x for x in wb.sheetnames))
d = mau_ct(); d['ben']['thau_phu'].update(co=True, ten='Công ty Thầu phụ Z', nguoi_nt='Ngô Văn P', chuc_vu_nt='Kỹ thuật', chi_huy_truong='Hà Văn Q', dai_dien='X', chuc_vu='GĐ')
with tempfile.TemporaryDirectory() as td:
    f = os.path.join(td, 'x.xlsx'); D.dung(d, f); wb = openpyxl.load_workbook(f)
    kt = [wb[x] for x in wb.sheetnames if 'khung_ten' in x][0]
    T('có nhà thầu phụ → BB công việc có người ký nhà thầu phụ (Đ22.5.c); khung tên Mẫu dấu 2 (4 ô)', 'Ngô Văn P' in chu_sheet(wb['D01-BBNT']) and 'nhà thầu phụ' in chu_sheet(kt) and 'Hà Văn Q' in chu_sheet(kt) and 'Mẫu dấu 2' in (kt.oddFooter.left.text or ''))
mau_ht = [m for m in MAU['mau'] if m['id'] == 'bb_nt_hoan_thanh'][0]; cb = []
k = D.ap_mau_rieng(mau_ht, {'base': 'bb_nt_hoan_thanh@3', 'them': [{'id': 'x9', 'chu': 'Sau ký'}], 'thu_tu': [x['id'] for x in mau_ht['khoi']] + ['x9']}, cb)
T('đoạn thêm sau khối chữ ký → tự đưa lên trước chữ ký', [x['id'] for x in k].index('x9') < [x['id'] for x in k].index('chu_ky') and cb, cb)
d = mau_ct(); d['cong_trinh']['bao_hanh_thang'] = 6; d['dot'][0]['ngay_de_nghi'] = '2026-09-28'
cb = D.kiem_tra(d)['canh_bao']
T('bảo hành < 12 tháng → cảnh báo khoản 5 Điều 32; nghiệm thu quá 24 giờ sau đề nghị → cảnh báo khoản 3 Điều 22', any('Điều 32' in x for x in cb) and any('24 giờ' in x for x in cb), cb)
d = mau_ct(); d['cong_trinh']['cap'] = 'Cấp I'
T('công trình cấp I, bảo hành 12 tháng → cảnh báo tối thiểu 24 tháng', any('tối thiểu 24 tháng' in x for x in D.kiem_tra(d)['canh_bao']))
d = mau_ct(); d['dot'][0]['ngay_de_nghi'] = '2026-10-09'
T('ngày đề nghị sau ngày nghiệm thu → lỗi chặn', any('đề nghị' in x for x in D.kiem_tra(d)['loi']))

print('4. Mẫu riêng (phần chỉnh trên mẫu gốc)')
cb = []
mau_ht = [m for m in MAU['mau'] if m['id'] == 'bb_nt_hoan_thanh'][0]
k = D.ap_mau_rieng(mau_ht, {'base': 'bb_nt_hoan_thanh@1', 'an': ['dd', 'can_cu'], 'sua': {'e': '7. Kết luận nghiệm thu: Đồng ý.', 'a': ''},
                            'them': [{'id': 'x1', 'chu': 'Ghi chú thêm'}], 'thu_tu': ['quoc_hieu', 'tieu_de', 'x1']}, cb)
idk = [x['id'] for x in k]
T('ẩn khối bắt buộc (PCCC, căn cứ) → không ẩn được, có cảnh báo', 'dd' in idk and 'can_cu' in idk and any('không ẩn được' in c for c in cb), cb)
T('sửa khối bắt buộc thành rỗng → giữ chữ gốc; sửa chữ thường → áp', [x for x in k if x['id'] == 'a'][0]['chu'].startswith('1. Tên hạng mục') and [x for x in k if x['id'] == 'e'][0]['chu'] == '7. Kết luận nghiệm thu: Đồng ý.')
T('thêm khối đoạn văn đúng vị trí', idk.index('x1') == 2, idk[:4])
cb = []
k = D.ap_mau_rieng(mau_ht, {'base': 'bb_nt_hoan_thanh@1', 'thu_tu': ['chu_ky', 'quoc_hieu']}, cb)
T('đổi thứ tự khối bắt buộc (chữ ký lên đầu) → giữ thứ tự gốc + cảnh báo', [x['id'] for x in k][0] == 'quoc_hieu' and any('thứ tự' in c for c in cb))
cb = []
D.ap_mau_rieng(mau_ht, {'base': 'bb_nt_hoan_thanh@0', 'thu_tu': ['khoi_cu']}, cb)
T('mẫu riêng làm trên bản gốc cũ / khối không còn → báo', any('bản' in c for c in cb) and any('không còn' in c for c in cb), cb)

cb = []
k = D.ap_mau_rieng(mau_ht, {'base': 'bb_nt_hoan_thanh@3', 'sua': {'dd': 'x', 'e': '7. Kết luận nghiệm thu: Đồng ý nghiệm thu.'}}, cb)
T('sửa khối 🔒 làm mất nhãn theo luật (PCCC → "x") → giữ chữ gốc + cảnh báo; sửa phần nội dung vẫn được', [x for x in k if x['id'] == 'dd'][0]['chu'].startswith('6. Đánh giá sự phù hợp') and any('phần chữ theo luật' in c for c in cb) and [x for x in k if x['id'] == 'e'][0]['chu'] == '7. Kết luận nghiệm thu: Đồng ý nghiệm thu.', cb)

print('4b. Bộ lớn: hiệu năng + khối ký')
import time, ct_web
d = mau_ct(); d['kl'] = [{'id': 'b%03d' % i, 'stt': str(i), 'noi_dung': 'Lắp đặt đèn LED %dW kèm cần đèn và dây lên đèn tuyến số %d' % (100 + i, i), 'dv': 'bộ', 'kl_tk': i + 0.5, 'kl_tt': None} for i in range(1, 501)]
d['dot'] = [{'id': 'd%d' % j, 'ngay': '2026-10-%02d' % (j + 1), 'ten_cong_viec': 'Đợt %d' % j, 'dia_diem': 'Tuyến', 'gio_bat_dau': '8 giờ', 'gio_ket_thuc': '10 giờ', 'ket_luan': 'Đạt.',
             'dong': {'b%03d' % i: i + 0.5 for i in range(j * 50 + 1, j * 50 + 51)}} for j in range(10)]
with tempfile.TemporaryDirectory() as td:
    ct_web.OUT = td; t0 = time.time(); r = json.loads(ct_web.chay('dung', json.dumps({'d': d}))); t1 = time.time()
    import xuat_pdf, pdfplumber
    xuat_pdf.xuat(os.path.join(td, 'ho_so.xlsx'), os.path.join(td, 'b.pdf'), FONTS, log=lambda *a: None); t2 = time.time()
    print('    dựng + định dạng %.1f s, PDF %.1f s' % (t1 - t0, t2 - t1))
    T('500 dòng × 10 đợt: dựng + PDF < 15 s trên máy (trình duyệt chậm ~2×, tiêu chí 30 s)', r['ok'] and t2 - t0 < 15, round(t2 - t0, 1))
    mo = []
    for i, p in enumerate(pdfplumber.open(os.path.join(td, 'b.pdf')).pages):
        tx = p.extract_text() or ''
        if 'ĐẠI DIỆN' in tx:
            bd = tx.split('ĐẠI DIỆN')[0]
            than = [l for l in bd.split('\n') if l.strip() and not l.startswith(('STT', 'Phụ lục'))]
            if not than: mo.append(i + 1)
    T('không trang nào chỉ có tiêu đề bảng lặp + khối ký (kéo theo dòng cuối bảng)', not mo, mo)

print('5. Kiểm tra trước khi tạo')
d = mau_ct(); d['ben']['giam_sat']['nguoi_nt'] = ''; d['ben']['giam_sat']['dai_dien'] = ''
kt = D.kiem_tra(d)
T('người ký giám sát trống → báo thiếu kèm biểu mẫu dùng', any(t['truong'] == 'ben.giam_sat.nguoi_nt' and any('Biên bản nghiệm thu công việc' in n for n in t['noi']) for t in kt['thieu']), kt['thieu'][:3])
d = mau_ct(); d['dot'][0]['ngay'] = '2026-08-01'
T('ngày nghiệm thu trước khởi công → lỗi chặn', any('trước ngày khởi công' in x for x in D.kiem_tra(d)['loi']))
d = mau_ct(); d['dot'][1]['dong']['k3'] = 300
T('Σ KL các đợt lệch KL thực tế → cảnh báo đúng dòng', any('Kéo rải cáp' in x for x in D.kiem_tra(d)['canh_bao']))
d = mau_ct(); d['danh_muc']['III.7']['ly_do'] = ''
T('chọn "Không áp dụng" mà không ghi lý do → lỗi', any('III.7' in x for x in D.kiem_tra(d)['loi']))
d = mau_ct(); d['ben']['thiet_ke']['co'] = False
with tempfile.TemporaryDirectory() as td:
    f = os.path.join(td, 'x.xlsx'); D.dung(d, f)
    T('tắt bên thiết kế → không có cột ký thiết kế', 'THIẾT KẾ' not in chu_sheet(openpyxl.load_workbook(f)['06-bb_nt_hoan_thanh']))
d = mau_ct(); d['cong_trinh']['ten'] = '=SUM(A1)'
with tempfile.TemporaryDirectory() as td:
    f = os.path.join(td, 'x.xlsx'); D.dung(d, f); c = [c for row in openpyxl.load_workbook(f)['BIA'].iter_rows() for c in row if c.value and 'SUM' in str(c.value)]
    T('chữ bắt đầu "=" vẫn là chữ, không thành công thức', c and c[0].data_type == 's')

print('6. Dữ liệu công trình: lưu, nạp, nâng cấp')
d = mau_ct(); s = json.dumps(d, ensure_ascii=False)
T('xuất/nhập JSON vòng tròn giữ nguyên', M.nap(s) == d)
for bad, ten in ((b'{hong', 'JSON lỗi'), (b'[]', 'không phải công trình'), (json.dumps({'schema_version': 99, 'cong_trinh': {}}).encode(), 'bản mới hơn')):
    try: M.nap(bad); T('nạp %s → báo lỗi' % ten, False)
    except ValueError as e: T('nạp %s → báo lỗi rõ' % ten, True)
d0 = mau_ct(); del d0['vat_lieu']; del d0['ht']['pccc']; del d0['ban_ve']
T('file thiếu khóa (bản cũ) → tự bổ sung mặc định', M.nap(json.dumps(d0))['vat_lieu'] == [] and 'pccc' in M.nap(json.dumps(d0))['ht'] and M.nap(json.dumps(d0))['ban_ve'] == [])
d0 = mau_ct(); d0['can_cu'][1] = 'Nghị định số 207/2026/NĐ-CP ngày 15/6/2026 của Chính phủ quy định chi tiết một số nội dung về quản lý chất lượng, thi công xây dựng và bảo trì công trình xây dựng'
d0['can_cu'][2] = 'Quyết định phê duyệt dự án/Báo cáo kinh tế - kỹ thuật số {cong_trinh.qd_duyet}'
T('file cũ: tự sửa câu căn cứ mặc định cũ (trích yếu NĐ 207, "số Quyết định số")', M.nap(json.dumps(d0))['can_cu'][1:3] == M.moi()['can_cu'][1:3])

print('7. Nhập dự toán')
with tempfile.TemporaryDirectory() as td:
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Du toan'
    ws['A1'] = 'BẢNG DỰ TOÁN CHI TIẾT'
    ws.append([]); ws.append(['STT', 'Mã hiệu', 'Nội dung công việc', 'Đơn vị', 'Khối lượng', 'Đơn giá']); ws.append([None, None, None, None, None, None])
    ws.merge_cells('A3:A4'); ws.merge_cells('C3:C4')
    ws.append(['I', None, 'PHẦN THÁO DỠ', None, None, None])
    ws.append([1, 'BA.1', 'Tháo dỡ bộ đèn', 'bộ', 40, 10000])
    ws.append([2, 'BA.2', 'Lắp đặt đèn LED', 'bộ', '=E6+1', 20000])
    ws.append([3, 'BA.3', 'Kéo rải cáp', 'm', '1.234,5', 1000])
    ws.append([4, 'BA.4', 'Dòng ẩn', 'cái', 9, 1]); ws.row_dimensions[9].hidden = True
    ws.append([None, None, 'Tổng cộng', None, None, None])
    f = os.path.join(td, 'dt.xlsx'); wb.save(f)
    B = DT.Bang(open(f, 'rb').read(), 'dt.xlsx'); luoi = B.sheet['Du toan']; g = DT.doan_cot(luoi)
    T('đoán đúng dòng tiêu đề + cột (STT, Mã, Nội dung, ĐV, KL)', g and g['cot'] == {'stt': 0, 'ma': 1, 'noi_dung': 2, 'dv': 3, 'kl': 4}, g)
    rows = DT.nhap(luoi, g['cot'], g['dong_dau'])
    nd = [(x['noi_dung'], x.get('kl_tk')) for x in rows]
    T('nhóm I, công thức chưa có giá trị lưu → tự tính (41), số VN 1.234,5; bỏ dòng ẩn và dòng tổng', nd == [('PHẦN THÁO DỠ', None), ('Tháo dỡ bộ đèn', 40.0), ('Lắp đặt đèn LED', 41.0), ('Kéo rải cáp', 1234.5)] and rows[0].get('nhom'), nd)
    T('mỗi dòng có mã ổn định', all(len(x['id']) == 12 for x in rows))
    cu = copy.deepcopy(rows); cu[2]['kl_tt'] = 42
    moi = DT.ghep_lai(cu, DT.nhap(luoi, g['cot'], g['dong_dau']))
    T('nhập lại dự toán giữ mã dòng cũ và KL thực tế đã sửa → đợt nghiệm thu không hỏng', [x['id'] for x in moi] == [x['id'] for x in cu] and moi[2]['kl_tt'] == 42)
    cu2 = copy.deepcopy(cu) + [{'id': 'tay001', 'nguon': 'tay', 'stt': '9', 'noi_dung': 'Dòng thêm tay', 'dv': 'cái', 'kl_tk': 2, 'kl_tt': None}]
    moi2 = DT.ghep_lai(cu2, DT.nhap(luoi, g['cot'], g['dong_dau']))
    T('nhập lại dự toán giữ dòng thêm tay (không có trong file)', moi2[-1]['id'] == 'tay001' and len(moi2) == len(cu) + 1)
    subprocess.run(['soffice', '--headless', '--convert-to', 'xls', '--outdir', td, f], capture_output=True, timeout=120)
    fx = os.path.join(td, 'dt.xls')
    if os.path.exists(fx):
        B2 = DT.Bang(open(fx, 'rb').read(), 'dt.xls'); l2 = list(B2.sheet.values())[0]; g2 = DT.doan_cot(l2)
        r2 = DT.nhap(l2, g2['cot'], g2['dong_dau'])
        T('đọc được file .xls cũ (qua xlrd)', [x['noi_dung'] for x in r2][:3] == ['PHẦN THÁO DỠ', 'Tháo dỡ bộ đèn', 'Lắp đặt đèn LED'], [x['noi_dung'] for x in r2])
    try: DT.Bang(b'khong phai excel', 'x.xlsx'); T('file hỏng → báo lỗi rõ', False)
    except ValueError as e: T('file hỏng → báo lỗi rõ, gợi ý lưu .xlsx', 'xlsx' in str(e))
for fthat in sys.argv[1:]:
    B = DT.Bang(open(fthat, 'rb').read(), os.path.basename(fthat))
    tot = 0
    for ten, luoi in B.sheet.items():
        g = DT.doan_cot(luoi)
        if g: tot += len(DT.nhap(luoi, g['cot'], g['dong_dau'])); print('    %s / %s: cột %s' % (os.path.basename(fthat), ten, g['cot']))
    T('file dự toán thật %s: đọc được dòng khối lượng' % os.path.basename(fthat), tot > 0, tot)

print('\nKết quả: %d/%d đạt' % (ok, ok + fail))
sys.exit(1 if fail else 0)
