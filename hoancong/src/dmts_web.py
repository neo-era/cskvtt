# Cầu nối worker <-> dmts.py cho tab "Tài sản theo tủ". Dữ liệu trên FS ảo của Pyodide: /work/dmts/.
import json, io, os, re, gc, zipfile, traceback
import dmts

OUT = '/work/dmts'
_S = {}          # trạng thái giữa các lệnh: built, meta, wb_in, ten


def _ok(**kw): return json.dumps(dict(ok=True, **kw), ensure_ascii=False, default=str)


def _doc(ten): return open(os.path.join(OUT, ten), 'rb').read()


def _ghi(ten, b):
    with open(os.path.join(OUT, ten), 'wb') as f: f.write(b)


def _ten_file(s):
    s = re.sub(r'[\\/:*?"<>|\x00-\x1f]+', ' ', s or '').strip()
    return re.sub(r'\s+', ' ', s)[:60] or 'Danh mục'


def _tien_do(da, tong, sheet):
    try:
        from js import dmtsTienDo
        dmtsTienDo(da, tong, sheet)
    except Exception: pass


def chay(k, arg_json):
    a = json.loads(arg_json or '{}')
    try:
        os.makedirs(OUT, exist_ok=True)
        if k == 'kiem_mau':
            return _ok(kieu=dmts.kieu_mau(_doc('mau.xlsx')))
        if k == 'xem':
            return _ok(phuong=dmts.xem_nguon(_doc('nguon.xlsx')))
        if k == 'lap':
            _S.clear(); gc.collect()
            import shutil; shutil.rmtree(os.path.join(OUT, 'pdf'), ignore_errors=True)
            nguon, mau = _doc('nguon.xlsx'), _doc('mau.xlsx')
            if a.get('kieu') == 'phuong':          # mỗi phường 1 sheet theo mẫu chốt (không PDF)
                built, meta = dmts.dung_phuong(mau, nguon, sheets=a.get('sheets') or None, gioi_han=a.get('gioi_han') or None, tien_do=_tien_do,
                                                co_gia=bool(a.get('co_gia', True)))
            else:
                built, meta = dmts.dung(mau, nguon, co_gia=bool(a.get('co_gia', True)), sheets=a.get('sheets') or None,
                                        gioi_han=a.get('gioi_han') or None, tien_do=_tien_do)
            _tien_do(-1, 0, 'Đang chèn biểu vào bản sao file nguồn…')
            ten = _ten_file(a.get('ten'))
            ket = dmts.chen(built, nguon, meta)
            tc = dmts.tieu_chi(nguon, ket, meta)
            f_main = 'Danh mục tài sản theo tủ - %s.xlsx' % ten
            _ghi('ket_qua.xlsx', ket); del ket, nguon, mau; gc.collect()
            _S.update(built=built, meta=meta, ten=ten, ten_nguon=a.get('ten_nguon') or 'file nguồn')
            loai = {}
            for c in meta['checks']: loai[c['loai']] = loai.get(c['loai'], 0) + 1
            return _ok(file=f_main, tieu_chi=tc, tonghop=meta['tonghop'], so_bieu=len(meta['bieu']), so_tu=len(meta['tus']), kieu=meta.get('kieu', 'tu'),
                       checks=meta['checks'], loai=loai,
                       bysheet={s: len(v) for s, v in meta['bysheet'].items()}, quy_tac=meta['quy_tac'])
        if k == 'pdf':          # một phường -> /work/dmts/phuong.pdf
            import xuat_pdf
            meta = _S['meta']
            if 'wb_in' not in _S: _S['wb_in'] = dmts.bang_in(_S['built'], meta)
            sh = a['sheet']
            wb = dmts.chi_hien(_S['wb_in'], meta, sh)
            R = xuat_pdf.xuat(wb, os.path.join(OUT, 'phuong.pdf'), a.get('fonts', '/app/fonts'), log=None)
            in_ = [t for t in R['trang'] if t[1] > 0]
            kp = {'trang': sum(t[1] for t in in_), 'bieu_in': len(in_), 'so_bieu': len(meta['bysheet'][sh]),
                  'dat': len(in_) == len(meta['bysheet'][sh]) and not R['canh_bao']}     # đếm chữ trong PDF làm ở bộ test (chậm trên trình duyệt)
            ten = 'Danh mục tài sản theo tủ - %s.pdf' % re.sub(r'[(].*$', '', sh.replace('.', ' ', 1)).strip()
            os.makedirs(os.path.join(OUT, 'pdf'), exist_ok=True)
            _ghi(os.path.join('pdf', ten), _doc('phuong.pdf'))
            return _ok(file=ten, kiem=kp, canh_bao=R['canh_bao'][:20])
        if k == 'bao_cao':      # báo cáo kết quả thực hiện: xlsx + pdf
            import xuat_pdf
            wb = dmts.bao_cao(_S['meta'], _S['ten_nguon'])
            bio = io.BytesIO(); wb.save(bio); _ghi('bao_cao.xlsx', bio.getvalue())
            if a.get('pdf', True): xuat_pdf.xuat(wb, os.path.join(OUT, 'bao_cao.pdf'), a.get('fonts', '/app/fonts'), log=None)
            elif os.path.exists(os.path.join(OUT, 'bao_cao.pdf')): os.remove(os.path.join(OUT, 'bao_cao.pdf'))
            return _ok(file='Báo cáo kết quả thực hiện - Danh mục tài sản theo tủ - %s' % _S['ten'])
        if k == 'zip':          # gộp PDF các phường
            d = os.path.join(OUT, 'pdf'); bio = io.BytesIO()
            with zipfile.ZipFile(bio, 'w', zipfile.ZIP_DEFLATED) as z:
                for f in sorted(os.listdir(d)): z.write(os.path.join(d, f), f)
            _ghi('pdf.zip', bio.getvalue())
            return _ok(file='Danh mục tài sản theo tủ - %s (PDF theo phường).zip' % _S['ten'])
        return json.dumps({'ok': False, 'error': 'lệnh lạ: %s' % k})
    except dmts.LoiDuLieu as e:
        return json.dumps({'ok': False, 'error': str(e), 'du_lieu': True}, ensure_ascii=False)
    except Exception as e:
        if e.__class__.__name__ == 'ThieuFont': raise
        return json.dumps({'ok': False, 'error': str(e) or e.__class__.__name__, 'trace': traceback.format_exc()[-1500:]}, ensure_ascii=False)
