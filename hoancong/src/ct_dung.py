# -*- coding: utf-8 -*-
"""Dung bo ho so hoan cong CONG TRINH tu cac KHOI (src/ct_mau.json) -> Excel (+ PDF qua xuat_pdf).
Moi bieu mau = 1 sheet; bieu mau theo dot/lo -> 1 sheet moi dot/lo. Chu nguoi dung luon ghi dang chuoi."""
import copy, json, os, re
import openpyxl
from openpyxl.worksheet.merge import MergedCellRange
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter as L
import ct_model as M, ct_truong as TR

FONT = 'Times New Roman'
CO, CO_BANG = 13, 12
MONG = Side(style='thin')
VIEN = Border(left=MONG, right=MONG, top=MONG, bottom=MONG)
LUOI = 24                      # luoi min 24 cot x 4 = 96 don vi rong (A4 doc, le 2,5/1,5 cm); bang chiem theo ti le cot
RONG_O = 4


def doc_mau():
    return M.doc_json('ct_mau.json')


# ---------------- mau rieng (phan chinh tren mau goc) ----------------
def nhan_bat_buoc(chu):
    """Phan nhan theo luat cua khoi khoa: chu truoc dau ':' moi dong (bo truong {…}) -> phai giu khi sua."""
    out = []
    for ln in str(chu or '').split('\n'):
        if ':' in ln:
            n = re.sub(r'\{[^}]*\}', '', ln.split(':', 1)[0]).strip()
            if len(n) > 3: out.append(n)
    return out


def ap_mau_rieng(mau, rieng, canh_bao):
    """mau goc + {'base','an','thu_tu','sua','them'} -> danh sach khoi. Khoi khoa: khong an, khong sua thanh rong,
    giu thu tu tuong doi giua cac khoi khoa."""
    if not rieng: return copy.deepcopy(mau['khoi'])
    ten = mau['ten']
    goc = {k['id']: copy.deepcopy(k) for k in mau['khoi']}
    base = rieng.get('base', '')
    if base and base != '%s@%s' % (mau['id'], mau.get('version', 1)):
        canh_bao.append('%s: mẫu riêng làm trên bản %s, mẫu gốc nay là bản %s — kiểm lại' % (ten, base, mau.get('version', 1)))
    thu_tu = [i for i in (rieng.get('thu_tu') or []) if i in goc or any(t.get('id') == i for t in rieng.get('them') or [])]
    for i in rieng.get('thu_tu') or []:
        if i not in goc and not any(t.get('id') == i for t in rieng.get('them') or []):
            canh_bao.append('%s: khối "%s" không còn trong mẫu gốc — bỏ qua' % (ten, i))
    for k in mau['khoi']:
        if k['id'] not in thu_tu: thu_tu.append(k['id'])
    khoa_goc = [k['id'] for k in mau['khoi'] if k.get('khoa')]
    khoa_moi = [i for i in thu_tu if i in khoa_goc]
    if khoa_moi != khoa_goc:
        canh_bao.append('%s: thứ tự các khối bắt buộc bị đổi — giữ thứ tự mẫu gốc' % ten)
        thu_tu = [k['id'] for k in mau['khoi']] + [t['id'] for t in rieng.get('them') or []]
    them = {t['id']: {'id': t['id'], 'loai': 'doan', 'chu': str(t.get('chu', ''))} for t in rieng.get('them') or []}
    an = set(rieng.get('an') or [])
    out = []
    for i in thu_tu:
        k = goc.get(i) or them.get(i)
        if k is None: continue
        if i in an:
            if k.get('khoa'): canh_bao.append('%s: khối bắt buộc "%s" không ẩn được — vẫn in' % (ten, i))
            else: continue
        s = (rieng.get('sua') or {}).get(i)
        if s is not None and 'chu' in k:
            mat = [x for x in nhan_bat_buoc(k['chu']) if x not in str(s)] if k.get('khoa') else []
            if k.get('khoa') and not str(s).strip(): canh_bao.append('%s: khối bắt buộc "%s" không để trống được — giữ chữ gốc' % (ten, i))
            elif mat: canh_bao.append('%s: khối bắt buộc "%s" phải giữ phần chữ theo luật ("%s") — giữ chữ gốc' % (ten, i, mat[0]))
            else: k['chu'] = str(s)
        out.append(k)
    ky = next((j for j, k in enumerate(out) if k['loai'] == 'chu_ky'), None)
    if ky is not None:
        sau = [k for k in out[ky + 1:] if k['id'] in them]
        if sau:
            canh_bao.append('%s: đoạn thêm không đặt sau khối chữ ký — đã đưa lên trước chữ ký' % ten)
            out = [k for k in out if k not in sau]; ky = next(j for j, k in enumerate(out) if k['loai'] == 'chu_ky')
            out[ky:ky] = sau
    return out


# ---------------- ve sheet ----------------
class Ve:
    def __init__(self, ws, ctx, thieu, noi):
        self.ws, self.ctx, self.thieu, self.noi = ws, ctx, thieu, noi
        self.n = LUOI; self.r = 1
        for i in range(1, LUOI + 1): ws.column_dimensions[L(i)].width = RONG_O

    def t(self, chu):
        return TR.thay(chu, self.ctx, self.thieu, self.noi)

    def o(self, r, c1, c2, v, dam=False, nghieng=False, gach=False, can='trai', co=CO, vien=False, wrap=True, so=False):
        ws = self.ws
        if c2 > c1:                                  # gop o nhanh: khong kiem trung (O(n^2) voi hang nghin o gop) — ta khong bao gio gop trung
            ws.merged_cells.ranges.add(MergedCellRange(ws, '%s%d:%s%d' % (L(c1), r, L(c2), r)))
            for c in range(c1 + 1, c2 + 1): ws._cells[(r, c)] = MergedCell(ws, r, c)
        x = ws.cell(r, c1)
        laso = so and isinstance(v, (int, float))
        if laso: x.value = v
        else:
            x.value = None if v is None else str(v)
            if isinstance(x.value, str): x.data_type = 's'          # chu bat dau '=' khong thanh cong thuc
        # kieu o dung lai (StyleArray) theo bo tham so: tranh bam/hash style hang tram nghin lan (cham tren trinh duyet)
        kc = ws.parent.__dict__.setdefault('_ct_kieu', {})
        key = (dam, nghieng, gach, can, co, vien, wrap, laso)
        st = kc.get(key)
        if st is None:
            x.font = Font(name=FONT, size=co, bold=dam, italic=nghieng, underline='single' if gach else None)
            x.alignment = Alignment(horizontal={'trai': 'left', 'giua': 'center', 'phai': 'right'}[can], vertical='center' if vien else 'top', wrap_text=wrap)
            if vien: x.border = VIEN
            if laso: x.number_format = '#,##0.000'
            kc[key] = copy.copy(x._style)
        else: x._style = copy.copy(st)
        if vien and c2 > c1:
            sv = kc.get('vien')
            if sv is None:
                m = ws._cells[(r, c1 + 1)]; m.border = VIEN; kc['vien'] = sv = copy.copy(m._style)
            for c in range(c1 + 1, c2 + 1): ws._cells[(r, c)]._style = copy.copy(sv)
        return x

    def dong(self, chu, **kw):
        for ln in str(chu).split('\n'):
            self.o(self.r, 1, self.n, ln, **kw); self.r += 1

    def chia(self, ti):
        """Cot bat dau phan sau khi chia luoi theo ti le ti."""
        return min(max(round(self.n * ti) + 1, 2), self.n)

    def nhom_cot(self, k, ti=None):
        """Chia luoi thanh k nhom cot (theo ti le ti, mac dinh deu) -> [(c1, c2)]."""
        ti = ti or [1] * k; tong = float(sum(ti)); out = []; bd = 1; acc = 0
        for j, w in enumerate(ti):
            acc += w; kt = self.n if j == k - 1 else max(bd, round(self.n * acc / tong))
            out.append((bd, kt)); bd = kt + 1
        return out

    # ---- cac loai khoi ----
    def quoc_hieu(self, k):
        cq = self.t(k.get('co_quan') or '')
        g = self.chia(0.4); r = self.r
        if cq and cq != TR.CHAM: self.o(r, 1, g - 1, cq, dam=True, can='giua', co=12)
        self.o(r, g, self.n, 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', dam=True, can='giua', co=12)
        self.o(r + 1, 1, g - 1, self.t(k.get('so_hieu') or ''), can='giua', co=12)
        self.o(r + 1, g, self.n, 'Độc lập - Tự do - Hạnh phúc', dam=True, gach=True, can='giua', co=13)
        self.o(r + 2, g, self.n, self.t(k.get('dia_danh') or ''), nghieng=True, can='giua', co=13)
        self.r += 4

    def tieu_de(self, k):
        for ln in k['dong']: self.o(self.r, 1, self.n, self.t(ln), dam=True, can='giua', co=k.get('co', 14)); self.r += 1
        self.r += 1

    def doan(self, k):
        dong = []
        for ln in str(k.get('chu', '')).split('\n'):           # dong chi co truong |tuy ma rong -> bo dong
            v = self.t(ln)
            if v.strip() or '|tuy' not in ln: dong.append(v)
        self.dong('\n'.join(dong), dam=k.get('dam', False), nghieng=k.get('nghieng', False), can=k.get('can', 'trai'), co=k.get('co', CO))

    def danh_sach(self, k):
        if k.get('tieu_de'): self.dong(self.t(k['tieu_de']))
        for s in TR.lay(self.ctx, k['nguon']) or []: self.dong('- ' + self.t(s) + ';')

    def _nguoi(self, b, kieu):
        """[(vai tro, ho ten, chuc vu)] cua ben b theo kieu ky: truc_tiep (Dieu 22.5), ht (Dieu 24.6), dai_dien."""
        if kieu == 'truc_tiep' and b in M.TEN_TRUC_TIEP:
            return [(M.TEN_TRUC_TIEP[b], '{ben.%s.nguoi_nt}' % b, '{ben.%s.chuc_vu_nt}' % b)]
        o = [('Người đại diện theo pháp luật hoặc người được ủy quyền', '{ben.%s.dai_dien}' % b, '{ben.%s.chuc_vu}' % b)]
        if kieu == 'ht' and b in M.NGUOI_2:
            f, ten = M.NGUOI_2[b]; o.append((ten, '{ben.%s.%s}' % (b, f), ten))
        return o

    def thanh_phan(self, k):
        if k.get('tieu_de'): self.dong(self.t(k['tieu_de']))
        ben = self.ctx['ben']; chu = 'abcdefgh'; j = 0; kieu = k.get('kieu', 'dai_dien')
        for b in k['ben']:
            x = ben.get(b) or {}
            if b in M.TUY_CHON and x.get('co') is False: continue
            self.dong('%s) %s: %s' % (chu[j], M.TEN_BEN[b], self.t('{ben.%s.ten}' % b))); j += 1
            for vai, ten, cv in self._nguoi(b, kieu):
                if vai == cv: self.dong('    - %s: Ông (Bà) %s' % (vai, self.t(ten)))
                else: self.dong('    - %s: Ông (Bà) %s, chức vụ: %s' % (vai, self.t(ten), self.t(cv)))

    def bang(self, k):
        if k.get('tieu_de'): self.dong(self.t(k['tieu_de']), dam=True, nghieng=True)
        cot = k['cot']; r0 = self.r
        nc = self.nhom_cot(len(cot), [c.get('rong', 12) for c in cot])
        for (c1, c2), c in zip(nc, cot): self.o(self.r, c1, c2, c['ten'], dam=True, can='giua', co=CO_BANG, vien=True)
        self.ws.print_title_rows = '%d:%d' % (r0, r0); self.r += 1
        rows = TR.lay(self.ctx, k['nguon']) or []
        if not rows:
            self.o(self.r, 1, self.n, '(Không có)', nghieng=True, can='giua', co=CO_BANG, vien=True); self.r += 1
        for x in rows:
            if x.get('nhom'):
                self.o(self.r, nc[0][0], nc[0][1], x.get('so', x.get('stt', '')), dam=True, can='giua', co=CO_BANG, vien=True)
                self.o(self.r, nc[1][0], self.n, x.get('ten', x.get('noi_dung', '')), dam=True, co=CO_BANG, vien=True); self.r += 1; continue
            for j, ((c1, c2), c) in enumerate(zip(nc, cot)):
                v = x.get(c['truong'])
                self.o(self.r, c1, c2, v if c.get('so') else ('' if v is None else v), can='phai' if c.get('so') else ('giua' if j == 0 else 'trai'),
                       co=CO_BANG, vien=True, so=c.get('so', False))
            self.r += 1
        self.r += 1

    def chu_ky(self, k):
        ben = [b for b in k['ben'] if not (b in M.TUY_CHON and (self.ctx['ben'].get(b) or {}).get('co') is False)]
        hang = [ben]                                     # 1 hang (toi da 5 ben) -> khoi ky nam tron 1 trang
        self.r += 1
        for h in hang:
            nc = self.nhom_cot(len(h)); r = self.r
            kieu = k.get('kieu', 'dai_dien'); cao = 0
            for b, (c1, c2) in zip(h, nc):
                co = 12 if len(h) <= 3 else 11
                self.o(r, c1, c2, 'ĐẠI DIỆN ' + M.TEN_KY[b], dam=True, can='giua', co=co)
                self.o(r + 1, c1, c2, k.get('ghi_chu', ''), nghieng=True, can='giua', co=10 if len(h) > 3 else 11)
                rr = r + 6
                for i, (vai, ten, cv) in enumerate(self._nguoi(b, kieu)):
                    if i: self.o(rr, c1, c2, vai, nghieng=True, can='giua', co=co - 1); rr += 5
                    self.o(rr, c1, c2, self.t(ten), dam=True, can='giua', co=co); rr += 1
                cao = max(cao, rr - r)
            self.r += cao + 1

    def khung_ten(self, k):
        """Mau dau ban ve hoan cong (PL IIb): cac hang chu goop ngang + hang o ky nam canh nhau."""
        r = self.r
        for i, d in enumerate(k['dong']):
            self.o(r, 1, self.n, self.t(d), dam=(i == 0 or 'HOÀN CÔNG' in d), can='giua', co=12, vien=True); r += 1
        oo = k['o_mau2'] if k.get('o_mau2') and (self.ctx['ben'].get('thau_phu') or {}).get('co') else k['o']   # Mau dau 2: co nha thau phu
        nc = self.nhom_cot(len(oo))
        for (c1, c2), o in zip(nc, oo):
            self.o(r, c1, c2, o['nhan'], can='giua', co=11, vien=True)
            for j in range(1, 5): self.o(r + j, c1, c2, '', vien=True, co=11)
            self.o(r + 5, c1, c2, self.t(o.get('ten', '')), dam=True, can='giua', co=11, vien=True)
        self.r = r + 7


def _luoi(khoi):
    for k in khoi:
        if k['loai'] == 'bang': return [c.get('rong', 12) for c in k['cot']]
    return None


def _ten_sheet(s, da):
    s = re.sub(r'[\[\]:*?/\\]', '-', s)[:31]; t = s; i = 2
    while t in da: t = (s[:28] + '-%d' % i); i += 1
    da.add(t); return t


def ve_mau(wb, mau, khoi, ctx, ten_sheet, thieu, da):
    ws = wb.create_sheet(_ten_sheet(ten_sheet, da))
    V = Ve(ws, ctx, thieu, mau['ten'] + (' – ' + ctx['_nhan'] if ctx.get('_nhan') else ''))
    for k in khoi:
        getattr(V, k['loai'])(k)
    ps = ws.page_setup; ps.paperSize = 9; ps.orientation = 'portrait'
    pm = ws.page_margins; pm.left = 2.5 / 2.54; pm.right = 1.5 / 2.54; pm.top = pm.bottom = 2 / 2.54
    ws.print_area = 'A1:%s%d' % (L(V.n), max(1, V.r))
    chan = mau.get('phu_luc') or ('Mẫu tham khảo – nội dung theo %s' % mau['luat'] if mau.get('luat') else 'Mẫu tham khảo')
    if mau['id'] == 'khung_ten_hc': chan += ' (Mẫu dấu %d)' % (2 if (ctx['ben'].get('thau_phu') or {}).get('co') else 1)
    if mau['id'] != 'bia':
        for hf in (ws.oddFooter, ws.evenFooter, ws.firstFooter):
            hf.left.text = chan; hf.left.font = FONT + ',Italic'; hf.left.size = 10
    return ws


def bieu_mau_can_lap(d):
    """Theo danh muc (trang thai 'app') -> tap id bieu mau."""
    dm = M.doc_json('ct_danhmuc.json'); can = {'bia', 'danh_muc', 'danh_muc_ql', 'bb_ban_giao'}
    for nh in dm['pl7']:
        for m in nh['muc']:
            if M.trang_thai(d, m['so'], m)[0] == 'app':
                can.update(m.get('mau', []))
    if d['vat_lieu']: can.add('bb_vat_lieu')
    return can


def kiem_tra(d, giu_wb=False):
    """Truoc khi tao: loi chan + canh bao + truong thieu (chay nhu dung that nhung khong luu)."""
    loi = M.kiem_ngay(d)
    for so, st in d['danh_muc'].items():
        if st.get('trang_thai') == 'khong' and not (st.get('ly_do') or '').strip():
            loi.append('Danh mục %s: chọn "Không áp dụng" phải ghi lý do' % so)
    canh = ['Đối chiếu khối lượng: "%s" — tổng các đợt %s, thực tế %s' % x for x in M.doi_chieu_dot(d)]
    if d['ton_tai']:                                          # Dieu 24.3: nghiem thu co dieu kien
        if 'có điều kiện' not in (d['ht'].get('ket_luan') or ''):
            loi.append('Nghiệm thu hoàn thành: có tồn tại → kết luận phải ghi "nghiệm thu có điều kiện"')
        if not (d['ht'].get('pham_vi') or '').strip():          # khoan 3 Dieu 24: gioi han pham vi su dung (neu co)
            canh.append('Nghiệm thu có điều kiện: chưa ghi giới hạn phạm vi sử dụng công trình (khoản 3 Điều 24 — ghi nếu có)')
        if any(not (x.get('thoi_han') or '').strip() for x in d['ton_tai']):
            loi.append('Nghiệm thu hoàn thành: mỗi tồn tại phải có thời hạn khắc phục')
    try: bh = float(d['cong_trinh'].get('bao_hanh_thang') or 0)
    except (TypeError, ValueError): bh = 0
    toi_thieu = 24 if d['cong_trinh'].get('cap') in ('Cấp đặc biệt', 'Cấp I') else 12
    if bh < toi_thieu: canh.append('Thời gian bảo hành %g tháng — tối thiểu %d tháng%s theo khoản 5 Điều 32 NĐ 207/2026' % (bh, toi_thieu, ' (công trình %s)' % d['cong_trinh']['cap'].lower() if toi_thieu == 24 else ' (24 tháng với công trình cấp đặc biệt, cấp I)'))
    for i, dt in enumerate(d['dot'], 1):                      # khoan 3 Dieu 22: nghiem thu trong 24 gio tu khi nhan de nghi
        dn, n = dt.get('ngay_de_nghi') or '', dt.get('ngay') or ''
        if dn and n and dn < n:
            import datetime as _d
            try:
                if (_d.date.fromisoformat(n[:10]) - _d.date.fromisoformat(dn[:10])).days > 1:
                    canh.append('Đợt %d: ngày nghiệm thu cách ngày đề nghị quá 24 giờ (khoản 3 Điều 22 NĐ 207/2026)' % i)
            except ValueError: pass
    dm = M.doc_json('ct_danhmuc.json'); chua = []
    for nh in dm['pl7']:
        for m in nh['muc']:
            if M.trang_thai(d, m['so'], m)[0] == 'dinh_kem' and not (d['danh_muc'].get(m['so'], {}).get('so_ngay') or '').strip(): chua.append(m['so'])
    if chua: canh.append('Danh mục: %d mục đính kèm chưa ghi số, ngày văn bản (%s)' % (len(chua), ', '.join(chua)))
    if 'danh_muc_bv' in bieu_mau_can_lap(d) and not d.get('ban_ve'): canh.append('Chưa nhập danh mục bản vẽ hoàn công (mục 5)')
    thieu = []
    wb, _ = dung(d, 'wb', thieu=thieu, canh_bao=canh)
    g = _gom(thieu)
    ky = [t for t in g if re.match(r'ben\.\w+\.(dai_dien|chuc_vu|nguoi_nt|chuc_vu_nt|giam_sat_truong|chi_huy_truong|chu_nhiem_tk|ten)$', t['truong'])]
    if ky: loi.append('Người ký: còn %d ô trống (tên đơn vị, người ký, chức vụ) — điền đủ trước khi tạo (xem danh sách bên dưới)' % len(ky))
    r = {'loi': loi, 'canh_bao': canh, 'thieu': g}
    if giu_wb: r['_wb'] = wb
    return r


def _gom(thieu):
    g = {}
    for t, noi in thieu: g.setdefault(t, [])
    for t, noi in thieu:
        if noi not in g[t]: g[t].append(noi)
    return [{'truong': t, 'noi': n} for t, n in g.items()]


def ngu_canh_goc(d):
    return M.ngu_canh(d, {'can_cu_nt': list(d.get('can_cu') or []), 'danh_muc': {'pl7': M.dong_danh_muc(d, 'pl7'), 'pl10': M.dong_danh_muc(d, 'pl10')},
                          'kl': M.dong_kl(d), 'thay_doi': [dict(x, stt=i) for i, x in enumerate(d['thay_doi'], 1)],
                          'ton_tai': [dict(x, stt=i) for i, x in enumerate(d['ton_tai'], 1)],
                          'ban_ve': [dict(x, stt=i) for i, x in enumerate(d.get('ban_ve') or [], 1)]})


def ctx_dot(base, d, i, dt, mid):
    """Ngu canh 1 dot (i tu 1) cho van ban de nghi / bien ban: ngay, so hieu rieng tung van ban."""
    dt2 = dict(dt); dt2['ghi_khuat_lap'] = ' (công việc khuất lấp — nghiệm thu trước khi lấp)' if dt.get('khuat_lap') else ''
    dt2['dong'] = M.dong_dot(d, dt)
    dn_so = (dt.get('so_de_nghi') or '').strip(); dn_ngay = dt.get('ngay_de_nghi') or dt.get('ngay') or ''
    cc = list(base['can_cu_nt'])
    cc.append('Văn bản đề nghị nghiệm thu %sngày %s của %s' % (('số ' + dn_so + ' ') if dn_so else '', TR.dinh(dn_ngay, 'ngay') if dn_ngay else TR.CHAM, '{ben.thi_cong.ten}'))
    if d['vat_lieu']: cc.append('Các biên bản nghiệm thu vật liệu, sản phẩm, thiết bị trước khi đưa vào sử dụng')
    if (dt.get('ket_qua_tn') or '').strip(): cc.append(dt['ket_qua_tn'].strip())
    cc.append('Nhật ký thi công xây dựng công trình')
    dt2['can_cu'] = cc
    if mid == 'de_nghi_nt':
        return dict(base, dot=dt2, _nhan='đợt %d' % i, ngay_lap=dn_ngay, nam_lap=dn_ngay[:4], so_hieu=('Số: ' + dn_so) if dn_so else 'Số: ……/ĐNNT')
    return dict(base, dot=dt2, _nhan='đợt %d' % i, ngay_lap=dt.get('ngay') or '', nam_lap=(dt.get('ngay') or '')[:4], so_hieu=dt.get('so_hieu') or 'Số: ……/BB')


def ctx_lo(base, i, lo):
    lo2 = dict(lo); lo2['dong'] = [dict(x, stt=j) for j, x in enumerate(lo.get('dong') or [], 1)]
    lo2['yeu_cau_khac'] = (lo.get('yeu_cau_khac') or '').strip() or 'Không.'
    return dict(base, lo=lo2, _nhan='lô %d' % i, ngay_lap=lo.get('ngay') or '', nam_lap=(lo.get('ngay') or '')[:4], so_hieu=lo.get('so_hieu') or 'Số: ……/BB')


def dung(d, out, thieu=None, canh_bao=None):
    thieu = [] if thieu is None else thieu; canh_bao = [] if canh_bao is None else canh_bao
    MAU = {m['id']: m for m in doc_mau()['mau']}
    can = bieu_mau_can_lap(d)
    wb = openpyxl.Workbook(); wb.remove(wb.active); da = set()
    base = ngu_canh_goc(d)
    so = 0; khoi_cua = {}
    def khoi(mid):
        if mid not in khoi_cua: khoi_cua[mid] = ap_mau_rieng(MAU[mid], d['mau_rieng'].get(mid), canh_bao)
        return khoi_cua[mid]
    for mid in ['bia', 'danh_muc', 'danh_muc_ql', 'bb_vat_lieu', 'dot', 'bang_kl', 'thay_doi_tk',
                'bb_nt_hoan_thanh', 'ton_tai', 'danh_muc_bv', 'khung_ten_hc', 'bb_ban_giao']:
        if mid == 'dot':                                  # moi dot: van ban de nghi roi bien ban, lien nhau
            for i, dt in enumerate(d['dot'], 1):
                for m2, tn in (('de_nghi_nt', 'DeNghi'), ('bb_nt_cong_viec', 'BBNT')):
                    if m2 in can: ve_mau(wb, MAU[m2], khoi(m2), ctx_dot(base, d, i, dt, m2), 'D%02d-%s' % (i, tn), thieu, da)
            continue
        if mid not in can: continue
        mau = MAU[mid]
        if mau['lap'] == 'moi_lo':
            for i, lo in enumerate(d['vat_lieu'], 1):
                ve_mau(wb, mau, khoi(mid), ctx_lo(base, i, lo), 'VL%02d-BBNT-VatLieu' % i, thieu, da)
        else:
            so += 1
            ve_mau(wb, mau, khoi(mid), dict(base), 'BIA' if mid == 'bia' else '%02d-%s' % (so, mau['id']), thieu, da)
    if out == 'wb': return wb, {'sheet': wb.sheetnames, 'thieu': _gom(thieu), 'canh_bao': canh_bao}
    if out:
        wb.save(out)
    return {'sheet': wb.sheetnames, 'thieu': _gom(thieu), 'canh_bao': canh_bao}
