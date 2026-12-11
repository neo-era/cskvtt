# -*- coding: utf-8 -*-
"""Cau noi tab Cong trinh (trinh duyet) <-> loi Python. Worker goi chay(k, arg_json) -> JSON.
Dau ra file (xlsx/pdf) ghi vao /work/ct/."""
import json, os, traceback
import ct_model as M, ct_dung as D, ct_dutoan as DT

OUT = '/work/ct'
_BANG = {}                                   # file du toan da doc (giu giua 2 lan goi)


def _d(a):
    return M.nap(json.dumps(a['d'], ensure_ascii=False)) if isinstance(a.get('d'), dict) else M.nap(a['d'])


def xem(d, mau_id, so=0):
    """Ban xem truoc 1 bieu mau: [{'r','c1','c2','chu','dam','nghieng','giua','vien','khoi'}] (dung lai bo ve that)."""
    import openpyxl, ct_truong as TR
    MAU = {m['id']: m for m in D.doc_mau()['mau']}
    mau = MAU[mau_id]; cb = []
    khoi = D.ap_mau_rieng(mau, d['mau_rieng'].get(mau_id), cb)
    base = M.ngu_canh(d, {'can_cu_nt': list(d.get('can_cu') or []), 'danh_muc': {'pl7': M.dong_danh_muc(d, 'pl7'), 'pl10': M.dong_danh_muc(d, 'pl10')},
                          'kl': M.dong_kl(d), 'thay_doi': [dict(x, stt=i) for i, x in enumerate(d['thay_doi'], 1)],
                          'ton_tai': [dict(x, stt=i) for i, x in enumerate(d['ton_tai'], 1)]})
    if mau['lap'] == 'moi_dot' and d['dot']:
        dt = dict(d['dot'][min(so, len(d['dot']) - 1)]); dt['dong'] = M.dong_dot(d, dt)
        dt['ghi_khuat_lap'] = ' (công việc khuất lấp — nghiệm thu trước khi lấp)' if dt.get('khuat_lap') else ''
        base['dot'] = dt
    if mau['lap'] == 'moi_lo' and d['vat_lieu']:
        lo = dict(d['vat_lieu'][min(so, len(d['vat_lieu']) - 1)]); lo['dong'] = [dict(x, stt=j) for j, x in enumerate(lo.get('dong') or [], 1)]
        base['lo'] = lo
    wb = openpyxl.Workbook(); thieu = []
    ws = wb.active; V = D.Ve(ws, base, thieu, mau['ten'])
    moc = []
    for k in khoi:
        r0 = V.r; getattr(V, k['loai'])(k); moc.append((k['id'], r0, V.r))
    gop = {}
    for m in ws.merged_cells.ranges: gop[(m.min_row, m.min_col)] = m.max_col
    out = []
    for row in ws.iter_rows():
        for c in row:
            if c.value in (None, '') and not (c.border and c.border.left and c.border.left.style): continue
            if c.coordinate in ws.merged_cells and (c.row, c.column) not in gop: continue
            kid = next((i for i, a, b in moc if a <= c.row < b), '')
            out.append({'r': c.row, 'c1': c.column, 'c2': gop.get((c.row, c.column), c.column), 'chu': '' if c.value is None else str(c.value),
                        'dam': bool(c.font.b), 'nghieng': bool(c.font.i), 'gach': bool(c.font.u), 'giua': c.alignment.horizontal == 'center',
                        'phai': c.alignment.horizontal == 'right', 'vien': bool(c.border and c.border.left and c.border.left.style), 'khoi': kid,
                        'so': isinstance(c.value, (int, float))})
    return {'o': out, 'so_dong': V.r, 'canh_bao': cb, 'thieu': D._gom(thieu)}


def chay(k, arg_json):
    try:
        a = json.loads(arg_json or '{}')
        if k == 'init':
            return _ok(mau=D.doc_mau(), danh_muc=M.doc_json('ct_danhmuc.json'), moi=M.moi(a.get('ten', '')),
                       ten_ben=M.TEN_BEN, ten_ky=M.TEN_KY, nguoi_2=M.NGUOI_2, truc_tiep=M.TEN_TRUC_TIEP, schema=M.SCHEMA)
        if k == 'nap':                                   # kiem + nang cap file JSON nhap tu may
            return _ok(d=M.nap(a['chuoi']))
        if k == 'kiem':
            return _ok(**D.kiem_tra(_d(a)))
        if k == 'xem':
            return _ok(**xem(_d(a), a['mau'], int(a.get('so', 0))))
        if k == 'dt_doc':
            buf = open(OUT + '/dutoan.bin', 'rb').read()
            B = DT.Bang(buf, a['ten']); _BANG['b'] = B
            sh = []
            for ten, luoi in B.sheet.items():
                g = DT.doan_cot(luoi)
                sh.append({'ten': ten, 'so_dong': len(luoi), 'doan': g, 'mau': [[('' if v is None else str(v))[:40] for v in r[:12]] for r in luoi[:30]]})
            return _ok(sheet=sh, loi=B.loi[:20])
        if k == 'dt_nhap':
            B = _BANG.get('b')
            if not B: raise ValueError('Chưa đọc file dự toán — chọn lại file')
            luoi = B.sheet[a['sheet']]
            rows = DT.nhap(luoi, {x: int(v) for x, v in a['cot'].items() if v not in (None, '', -1)}, int(a['dong_dau']))
            if a.get('cu'): rows = DT.ghep_lai(a['cu'], rows)
            return _ok(kl=rows)
        if k == 'dung':
            d = _d(a); kt = D.kiem_tra(d)
            if kt['loi']: return _ok(chan=True, **kt)
            os.makedirs(OUT, exist_ok=True)
            R = D.dung(d, OUT + '/ho_so_tho.xlsx')
            import dinhdang_in
            dinhdang_in.fmt(OUT + '/ho_so_tho.xlsx', OUT + '/ho_so.xlsx')
            return _ok(sheet=R['sheet'], canh_bao=kt['canh_bao'] + R['canh_bao'], thieu=kt['thieu'])
        raise ValueError('Lệnh không hỗ trợ: %s' % k)
    except ValueError as e:
        return json.dumps({'ok': False, 'error': str(e)}, ensure_ascii=False)
    except Exception as e:
        return json.dumps({'ok': False, 'error': '%s: %s' % (e.__class__.__name__, e), 'trace': traceback.format_exc()[-1500:]}, ensure_ascii=False)


def _ok(**kw):
    kw['ok'] = True
    return json.dumps(kw, ensure_ascii=False, default=str)
