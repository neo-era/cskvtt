/* Tab "Công trình" — hồ sơ hoàn thành công trình xây dựng (NĐ 207/2026/NĐ-CP). Nạp riêng khi mở tab.
   Lõi Python (src/ct_*.py) chạy trong worker dùng chung; ở đây chỉ giao diện + lưu IndexedDB. */
(function () {
  'use strict';
  const HC = window.HC; const $ = (id) => document.getElementById(id);
  const el = (tag, attrs, ...kids) => {
    const e = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs || {})) {
      if (v == null || v === false) continue;
      if (k === 'class') e.className = v; else if (k === 'text') e.textContent = v;
      else if (k.startsWith('on')) e.addEventListener(k.slice(2), v); else e.setAttribute(k, v === true ? '' : v);
    }
    for (const c of kids.flat()) if (c != null && c !== false) e.append(c.nodeType ? c : document.createTextNode(c));
    return e;
  };
  const MUC = [['dm', 'Danh mục hồ sơ'], ['tt', 'Thông tin công trình'], ['kl', 'Khối lượng & vật tư'], ['dot', 'Đợt nghiệm thu'], ['ht', 'Nghiệm thu hoàn thành'], ['mau', 'Biểu mẫu & khối'], ['tao', 'Tạo hồ sơ']];
  const TEN_TT = {app: 'App lập', dinh_kem: 'Đính kèm', khong: 'Không'};
  const S = {init: null, d: null, ds: [], muc: 'dm', loc: '', kiem: null, mauChon: '', khoiChon: '', dotXem: 0, xem: null, dt: null, cho: {}, luu: 0, ban: false, rev0: 0};
  let seq = 0, tKiem = 0, tLuu = 0;
  const TAB = Math.random().toString(36).slice(2, 10);       // ma tab nay: nhan biet ban ghi cua tab khac cung rev
  const bc = ('BroadcastChannel' in window) ? new BroadcastChannel('hc-ct') : null;

  // ---------- worker ----------
  function goi(k, arg, buf) {
    return new Promise((res, rej) => {
      const id = ++seq; S.cho[id] = {res, rej};
      HC.worker.postMessage(Object.assign({type: 'ct', id, k, arg: JSON.stringify(arg || {})}, buf ? {buf} : {}), buf ? [buf] : []);
    });
  }
  window.CT = {nhan(m) {
    const c = S.cho[m.id]; if (!c) return; delete S.cho[m.id];
    if (m.type === 'ctfail') c.rej(new Error(m.msg)); else c.res(m);
  }};
  const nhanJS = (m) => { const r = JSON.parse(m.res); if (!r.ok) throw new Error(r.error); return r; };

  // ---------- luu tru ----------
  async function luuNgay() {
    const d = S.d; if (!d) return;
    const tren = await HC.IDB.get('ct:' + d.id);
    if (S.daXoa || (!tren && S.rev0 > 0)) { S.daXoa = true; S.xungDot = true; veXungDot(); return; }   // da xoa o tab khac: khong ghi song lai
    if (tren && tren.rev > S.rev0) { S.xungDot = true; veXungDot(); return; }
    d.rev = (d.rev || 0) + 1; S.rev0 = d.rev; d.ghi_boi = TAB;
    await HC.IDB.set('ct:' + d.id, d);
    const lai = await HC.IDB.get('ct:' + d.id);                // 2 tab ghi gan nhu cung luc: ai bi ghi de thi bao xung dot
    if (lai && lai.ghi_boi !== TAB) { S.xungDot = true; veXungDot(); return; }
    const meta = {id: d.id, ten: d.cong_trinh.ten || d.ten || '(chưa đặt tên)', t: Date.now()};
    const ds = (await HC.IDB.get('ct_ds')) || [];         // doc lai danh sach that (tab khac co the vua them/xoa) roi gop
    const i = ds.findIndex(x => x.id === d.id); if (i < 0) ds.unshift(meta); else ds[i] = meta;
    S.ds = ds; await HC.IDB.set('ct_ds', ds);
    if (i < 0) veChon();
    const tt = $('ctTen'); if (tt) tt.textContent = meta.ten; const so = document.querySelector('#ctChon option[value="' + d.id + '"]'); if (so) so.textContent = meta.ten;
    S.luu = Date.now(); const L = $('ctLuu'); if (L) L.textContent = 'Đã lưu ' + new Date(S.luu).toLocaleTimeString('vi-VN', {hour: '2-digit', minute: '2-digit'});
    if (bc) bc.postMessage({id: d.id, rev: d.rev, ds: i < 0, tab: TAB});
  }
  function veChon() {
    const sel = $('ctChon'); if (!sel) return; const v = sel.value; sel.textContent = '';
    S.ds.forEach(x => sel.append(el('option', {value: x.id, text: x.ten}))); sel.value = S.d ? S.d.id : v;
  }
  function doi() { clearTimeout(tLuu); tLuu = setTimeout(luuNgay, 400); clearTimeout(tKiem); tKiem = setTimeout(kiem, 900); }
  if (bc) bc.onmessage = async (e) => {
    if (e.data.ds || e.data.xoa) { S.ds = (await HC.IDB.get('ct_ds')) || []; veChon(); }
    if (S.d && e.data.xoa === S.d.id) { S.daXoa = true; S.xungDot = true; veXungDot(); return; }
    if (S.d && e.data.id === S.d.id && e.data.tab !== TAB && e.data.rev >= S.rev0) { S.xungDot = true; veXungDot(); }   // >=: cung rev ma tab khac ghi
  };
  function veXungDot() {
    const b = $('ctXd'); if (!b) return; b.hidden = !S.xungDot;
    const t = b.querySelector('.xd-t'); if (t) t.textContent = S.daXoa ? 'Công trình này đã bị xoá ở tab/cửa sổ khác. Thay đổi ở đây không được lưu — bấm "Xuất JSON" nếu cần giữ lại.' : 'Công trình này vừa được sửa ở tab/cửa sổ khác. Thay đổi ở đây tạm dừng lưu để không ghi đè.';
    const n = b.querySelector('button'); if (n) n.hidden = !!S.daXoa;
  }
  async function moCT(id) {
    const d = await HC.IDB.get('ct:' + id); if (!d) return;
    const r = nhanJS(await goi('nap', {chuoi: JSON.stringify(d)}));       // nang cap file cu
    S.d = r.d; S.rev0 = S.d.rev || 0; S.xungDot = false; S.daXoa = false; await HC.IDB.set('ct_cur', id);
    S.kiem = null; S.mauChon = ''; S.xem = null; ve(); kiem();
  }
  async function taoMoi() {
    const d = JSON.parse(JSON.stringify(S.init.moi)); d.id = Math.random().toString(16).slice(2, 14); d.rev = 0;
    S.d = d; S.rev0 = 0; S.daXoa = false; S.xungDot = false; await luuNgay(); await HC.IDB.set('ct_cur', d.id); S.muc = 'tt'; S.kiem = null; ve(); kiem();
  }

  // ---------- kiem tra (truong thieu, loi chan) ----------
  async function kiem() {
    if (!S.d || !HC.ready()) return;
    try { S.kiem = nhanJS(await goi('kiem', {d: S.d})); veNav(); if (S.muc === 'tao') veMain(); danhDauThieu(); } catch (e) { /* bo qua, lan sau */ }
  }
  const NHAN = {ten: 'tên đơn vị', dai_dien: 'người đại diện', chuc_vu: 'chức vụ', nguoi_nt: 'người trực tiếp ký BB nghiệm thu công việc', chuc_vu_nt: 'chức vụ người trực tiếp',
    giam_sat_truong: 'giám sát trưởng', chi_huy_truong: 'chỉ huy trưởng', chu_nhiem_tk: 'chủ nhiệm thiết kế', nguoi_lap: 'người lập bản vẽ hoàn công',
    dia_diem: 'địa điểm', dia_danh: 'địa danh', loai_cap: 'loại, cấp công trình', qd_duyet: 'QĐ phê duyệt', ngay_khoi_cong: 'ngày khởi công', ngay_hoan_thanh: 'ngày hoàn thành',
    ngay_nt_hoan_thanh: 'ngày nghiệm thu hoàn thành', bao_hanh_thang: 'thời gian bảo hành', so: 'số', ngay: 'ngày', gia_tri: 'giá trị', ten_cong_viec: 'tên công việc',
    gio_bat_dau: 'giờ bắt đầu', gio_ket_thuc: 'giờ kết thúc', ket_luan: 'kết luận', doi_tuong: 'tên, quy mô công trình được nghiệm thu', danh_gia: 'đánh giá sự phù hợp', pccc: 'phòng cháy chữa cháy',
    dk_a: 'điều kiện a (thi công đủ theo thiết kế)', dk_b: 'điều kiện b (đã nghiệm thu công việc)', dk_c: 'điều kiện c (kết quả thí nghiệm, đo kiểm, chạy thử)', dk_d: 'điều kiện d (PCCC, môi trường)',
    pham_vi: 'giới hạn phạm vi sử dụng', so_de_nghi: 'số văn bản đề nghị', ngay_de_nghi: 'ngày văn bản đề nghị', goi_thau: 'gói thầu'};
  function tenTruong(t) {
    const p = t.split('.'), cuoi = NHAN[p[p.length - 1]] || p[p.length - 1];
    if (p[0] === 'ben' && S.init) return (S.init.ten_ben[p[1]] || p[1]).replace(/^Đại diện /, '') + ': ' + cuoi;
    return ({cong_trinh: 'Công trình', hop_dong: 'Hợp đồng', dot: 'Đợt nghiệm thu', lo: 'Lô vật tư', ht: 'Nghiệm thu hoàn thành'}[p[0]] || p[0]) + ': ' + cuoi;
  }
  const mucLoi = (l) => /^Danh mục/.test(l) ? 'dm' : /^Đợt/.test(l) ? 'dot' : /^Người ký/.test(l) ? 'tt' : /^Nghiệm thu hoàn thành/.test(l) ? 'ht' : /^Lô/.test(l) ? 'kl' : 'kl';
  const mucCua = (t) => t.startsWith('dot.') ? 'dot' : t.startsWith('lo.') ? 'kl' : t.startsWith('ht.') ? 'ht' : 'tt';
  function demThieu() {
    const c = {}; if (!S.kiem) return c;
    for (const t of S.kiem.thieu) c[mucCua(t.truong)] = (c[mucCua(t.truong)] || 0) + 1;
    for (const l of S.kiem.loi) { const m = mucLoi(l); c[m] = (c[m] || 0) + 1; }
    return c;
  }
  function danhDauThieu() {
    if (!S.kiem) return;
    document.querySelectorAll('#vCT [data-p]').forEach(inp => {
      const p = inp.dataset.p; const pc = p.replace(/^(dot|vat_lieu)\.\d+\./, (m, g) => (g === 'vat_lieu' ? 'lo' : g) + '.'); const t = S.kiem.thieu.find(x => x.truong === p || x.truong === pc);
      const old = inp.parentNode.querySelector('.thieu'); if (old) old.remove();
      if (t && !String(inp.value || '').trim()) {
        inp.setAttribute('aria-invalid', 'true'); const id = 'th-' + p.replace(/\./g, '-');
        const s = el('span', {class: 'thieu', id, text: 'Thiếu · dùng ở ' + t.noi.slice(0, 3).join('; ') + (t.noi.length > 3 ? '…' : '')});
        inp.setAttribute('aria-describedby', id); inp.parentNode.append(s);
      } else { inp.removeAttribute('aria-invalid'); inp.removeAttribute('aria-describedby'); }
    });
  }

  // ---------- truong nhap gan voi duong dan ----------
  const lay = (p) => p.split('.').reduce((o, k) => (o == null ? undefined : o[k]), S.d);
  function dat(p, v) { const ks = p.split('.'); let o = S.d; ks.slice(0, -1).forEach(k => { o = o[k] = o[k] || {}; }); o[ks[ks.length - 1]] = v; doi(); }
  function truong(p, nhan, o) {
    o = o || {}; const id = 'f-' + p.replace(/\./g, '-');
    const v = lay(p); let inp;
    if (o.loai === 'textarea') inp = el('textarea', {id, 'data-p': p, rows: o.dong || 3, placeholder: o.ph || null});
    else inp = el('input', {id, 'data-p': p, type: o.loai || 'text', inputmode: o.so ? 'decimal' : null, placeholder: o.ph || null});
    inp.value = v == null ? '' : v;
    inp.addEventListener('input', () => {
      let x = inp.value;
      if (o.so) { const t = String(x).trim(); x = t === '' ? null : docSo(t);
        if (t !== '' && x == null) { inp.setAttribute('aria-invalid', 'true'); inp.title = 'Nhập số (dấu phẩy là phần thập phân)'; return; }
        inp.removeAttribute('aria-invalid'); }
      dat(p, x); });
    return el('div', {class: 'ct-f' + (o.full ? ' full' : '')}, el('label', {for: id, text: nhan}), inp, o.goi ? el('span', {class: 'goi', text: o.goi}) : null);
  }

  // ---------- khung ----------
  function ve() {
    const root = $('ctRoot'); root.textContent = '';
    const sel = el('select', {id: 'ctChon', 'aria-label': 'Chọn công trình', onchange: (e) => moCT(e.target.value)});
    S.ds.forEach(x => sel.append(el('option', {value: x.id, text: x.ten})));
    if (S.d) sel.value = S.d.id;
    const fIn = el('input', {type: 'file', accept: '.json,application/json', hidden: true, onchange: nhapJSON});
    root.append(el('div', {class: 'ct-top'},
      S.ds.length ? sel : null,
      el('button', {class: 'btn ghost small', type: 'button', onclick: taoMoi, text: '+ Công trình mới'}),
      S.d ? el('button', {class: 'btn ghost small', type: 'button', onclick: xuatJSON, text: 'Xuất JSON'}) : null,
      el('button', {class: 'btn ghost small', type: 'button', onclick: () => fIn.click(), text: 'Nhập JSON'}), fIn,
      S.d ? el('button', {class: 'btn ghost small', type: 'button', onclick: xoaCT, text: 'Xoá'}) : null,
      el('span', {class: 'luu', id: 'ctLuu', 'aria-live': 'polite', text: S.luu ? 'Đã lưu ' + new Date(S.luu).toLocaleTimeString('vi-VN', {hour: '2-digit', minute: '2-digit'}) : ''})));
    root.append(el('div', {class: 'ct-xd', id: 'ctXd', hidden: !S.xungDot, role: 'alert'}, el('span', {class: 'xd-t', text: 'Công trình này vừa được sửa ở tab/cửa sổ khác. Thay đổi ở đây tạm dừng lưu để không ghi đè.'}),
      el('button', {class: 'btn small', type: 'button', onclick: () => { if (confirm('Tải bản mới nhất sẽ bỏ các thay đổi chưa lưu ở tab này. Muốn giữ thì bấm Huỷ rồi "Xuất JSON" trước. Tiếp tục?')) moCT(S.d.id); }, text: 'Tải bản mới nhất'})));
    if (S.xungDot) veXungDot();
    if (!S.d) {
      root.append(el('section', {class: 'card'}, el('h2', {text: 'Hồ sơ hoàn thành công trình'}),
        el('p', {class: 'sub', text: 'Lập trọn bộ hồ sơ hoàn thành công trình xây dựng chiếu sáng theo Nghị định 207/2026/NĐ-CP: danh mục (Phụ lục VII, X), biên bản nghiệm thu vật liệu, công việc, hoàn thành, bảng khối lượng, khung tên bản vẽ hoàn công… Mọi biểu mẫu dựng từ khối, xuất Excel + PDF. Dữ liệu chỉ lưu trên máy này (xuất JSON để sao lưu).'}),
        el('button', {class: 'btn', type: 'button', onclick: taoMoi, text: 'Tạo công trình đầu tiên'})));
      return;
    }
    const nav = el('nav', {class: 'ct-nav', 'aria-label': 'Các mục hồ sơ'});
    const side = el('aside', {class: 'card ct-side'},
      el('div', {class: 'ten', id: 'ctTen', text: S.d.cong_trinh.ten || '(chưa đặt tên công trình)'}),
      el('div', {class: 'meta', text: [S.d.cong_trinh.dia_diem, S.d.hop_dong.so && ('HĐ ' + S.d.hop_dong.so)].filter(Boolean).join(' · ')}),
      el('div', {class: 'ct-prog', id: 'ctProg'}), nav,
      el('div', {class: 'ct-mnav'}, el('button', {type: 'button', id: 'ctMnavBtn', 'aria-expanded': 'false', onclick: (e) => {
        const n = e.currentTarget.nextSibling; const mo = n.hidden; n.hidden = !mo; e.currentTarget.setAttribute('aria-expanded', mo); }}), el('nav', {class: 'ct-nav', id: 'ctMnav', hidden: true, 'aria-label': 'Các mục hồ sơ'})));
    root.append(el('div', {class: 'ct-wrap'}, side, el('div', {class: 'ct-main', id: 'ctMain'})));
    veNav(); veMain();
  }
  function veNav() {
    const dem = demThieu();
    for (const nav of document.querySelectorAll('#vCT .ct-nav')) {
      nav.textContent = '';
      MUC.forEach(([id, ten], i) => {
        const n = dem[id] || 0;
        nav.append(el('button', {type: 'button', 'aria-current': S.muc === id ? 'true' : 'false', onclick: () => chonMuc(id)},
          el('span', {class: 'so', text: String(i + 1)}), ten,
          id !== 'mau' && S.kiem ? el('span', {class: 'dem' + (n ? '' : ' ok'), text: n ? n + ' thiếu' : 'đủ'}) : null));
      });
    }
    const i = MUC.findIndex(x => x[0] === S.muc); const b = $('ctMnavBtn');
    if (b) { b.textContent = ''; b.append('Mục ' + (i + 1) + '/' + MUC.length + ': ' + MUC[i][1], el('span', {'aria-hidden': 'true', text: '▾'})); }
    const P = $('ctProg');
    if (P && S.kiem) {
      const tong = 40, th = Math.min(tong, S.kiem.thieu.length + S.kiem.loi.length); const pt = Math.round(100 * (tong - th) / tong);
      P.textContent = ''; P.append(el('span', {class: 'bar'}, el('i', {style: 'width:' + pt + '%'})), el('span', {text: pt + '% đủ thông tin'}));
    }
  }
  function chonMuc(id) {
    S.muc = id; veNav(); veMain(); const m = $('ctMnav'); if (m) { m.hidden = true; $('ctMnavBtn').setAttribute('aria-expanded', 'false'); }
    const t = $('ctMain'); if (t) t.querySelector('h2') && t.querySelector('h2').focus({preventScroll: false});
  }
  function the(tieu, sub, ...kids) {
    return el('section', {class: 'card'}, el('h2', {tabindex: '-1', text: tieu}), sub ? el('p', {class: 'sub', text: sub}) : null, ...kids);
  }
  function nutTiep() {
    const i = MUC.findIndex(x => x[0] === S.muc); if (i >= MUC.length - 1) return null;
    return el('div', {class: 'ct-hang', style: 'justify-content:flex-end'}, el('button', {class: 'btn', type: 'button', onclick: () => chonMuc(MUC[i + 1][0]), text: 'Tiếp: ' + MUC[i + 1][1] + ' ›'}));
  }
  function veMain() {
    const M = $('ctMain'); if (!M) return; M.textContent = '';
    ({dm: veDM, tt: veTT, kl: veKL, dot: veDot, ht: veHT, mau: veMau, tao: veTao})[S.muc](M);
    const n = nutTiep(); if (n) M.append(n);
    danhDauThieu();
  }

  // ---------- 1. Danh muc ----------
  function seg(tt, chon) {
    const g = el('div', {class: 'ct-seg', role: 'radiogroup', 'aria-label': 'Cách có hồ sơ'});
    const ks = Object.keys(TEN_TT);
    ks.forEach((k, i) => g.append(el('button', {type: 'button', role: 'radio', 'aria-checked': tt === k ? 'true' : 'false', tabindex: tt === k ? '0' : '-1', text: TEN_TT[k],
      onclick: () => chon(k), onkeydown: (e) => {
        if (!['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(e.key)) return; e.preventDefault();
        const j = (i + (e.key === 'ArrowRight' || e.key === 'ArrowDown' ? 1 : ks.length - 1)) % ks.length; chon(ks[j], true);
      }})));
    return g;
  }
  function dongDM(m, key, tenMau) {
    const st = S.d.danh_muc[key] = S.d.danh_muc[key] || {trang_thai: m.mac_dinh, so_ngay: '', ban: 'goc', so_trang: '', ly_do: m.ly_do || '', ghi_chu: ''};
    if (S.loc && st.trang_thai !== S.loc) return null;
    const w = el('div', {class: 'ct-dm', id: 'dm-' + key.replace(/\./g, '-')});
    const ve1 = () => {
      w.textContent = '';
      const chon = (k, fo) => { st.trang_thai = k; doi(); ve1(); if (fo) w.querySelector('[aria-checked="true"]').focus(); };
      w.append(el('div', {class: 's', text: key.replace(/^X\./, 'X.')}), el('div', {class: 't', text: m.ten}), seg(st.trang_thai, chon));
      const x = el('div', {class: 'x'});
      const o = (k, nhan, ph) => { const i = el('input', {class: 'ct-in', 'aria-label': nhan + ' – mục ' + key, placeholder: ph || nhan}); i.value = st[k] || ''; i.addEventListener('input', () => { st[k] = i.value; doi(); if (k === 'ly_do') i.setAttribute('aria-invalid', i.value.trim() ? 'false' : 'true'); }); return i; };
      if (st.trang_thai === 'dinh_kem') {
        const b = el('select', {class: 'ct-in', 'aria-label': 'Loại bản – mục ' + key, onchange: (e) => { st.ban = e.target.value; doi(); }}, ['goc', 'sao', 'dien_tu'].map(v => el('option', {value: v, text: {goc: 'Bản gốc', sao: 'Bản sao', dien_tu: 'Bản điện tử'}[v]})));
        b.value = st.ban || 'goc'; x.append(o('so_ngay', 'Số, ngày văn bản', 'Số, ngày văn bản'), b, o('so_trang', 'Số trang', 'Số trang'));
        const dt = el('input', {type: 'checkbox', id: 'dt-' + key.replace(/\./g, '-')}); dt.checked = st.dien_tu !== false;
        dt.addEventListener('change', () => { st.dien_tu = dt.checked; doi(); });
        x.append(el('label', {class: 'ct-chk', for: dt.id}, dt, 'Có bản điện tử'));
      } else if (st.trang_thai === 'khong') {
        x.className = 'x mot'; const i = o('ly_do', 'Lý do không áp dụng (bắt buộc)', m.goi_y ? 'vd: ' + m.goi_y : null); i.setAttribute('aria-invalid', (st.ly_do || '').trim() ? 'false' : 'true'); x.append(i);
      } else {
        const rong = {'III.1': ['thay_doi', 'thay đổi thiết kế'], 'III.12': ['ton_tai', 'tồn tại']}[key];
        x.className = 'x mot'; x.append(el('span', {class: 'appnote', text: (tenMau ? 'App lập: ' + tenMau : 'Kèm theo hồ sơ này (app ghi "Kèm theo hồ sơ này" ở danh mục)') +
          (rong && !(S.d[rong[0]] || []).length ? ' — chưa có ' + rong[1] + ' nào (mục 5) nên danh mục tự ghi "Không áp dụng"' : '')}));
      }
      if (m.goi_y && st.trang_thai !== 'khong') x.append(el('span', {class: 'appnote', text: 'Gợi ý: ' + m.goi_y}));
      w.append(x);
    };
    ve1(); return w;
  }
  function veDM(M) {
    const tenMau = (ids) => (ids || []).map(i => (S.init.mau.mau.find(m => m.id === i) || {}).ten).filter(Boolean).join('; ');
    const loc = el('div', {class: 'ct-loc', role: 'group', 'aria-label': 'Lọc theo cách có'},
      [['', 'Tất cả'], ['app', 'App lập'], ['dinh_kem', 'Đính kèm'], ['khong', 'Không áp dụng']].map(([k, t]) => el('button', {type: 'button', 'aria-pressed': S.loc === k ? 'true' : 'false', text: t, onclick: () => { S.loc = k; veMain(); }})),
      el('button', {type: 'button', text: 'Áp mặc định chiếu sáng', onclick: () => { if (!confirm('Đặt lại mọi mục danh mục về mặc định cho công trình chiếu sáng? (số, ngày văn bản đã nhập vẫn giữ)')) return; apMacDinh(); veMain(); }}));
    const ds = el('div');
    S.init.danh_muc.pl7.forEach(nh => {
      ds.append(el('div', {class: 'ct-nhom', text: nh.nhom + '. ' + nh.ten_nhom}));
      nh.muc.forEach(m => ds.append(dongDM(m, m.so, tenMau(m.mau))));
    });
    ds.append(el('div', {class: 'ct-nhom', text: 'Phụ lục X — ' + (S.init.danh_muc.ten_pl10 || 'Hồ sơ phục vụ quản lý, sử dụng')}));
    S.init.danh_muc.pl10.forEach(m => ds.append(dongDM(m, 'X.' + m.so, '')));
    M.append(the('Danh mục hồ sơ hoàn thành công trình', 'Phụ lục VII (31 mục) và Phụ lục X (11 mục) Nghị định 207/2026/NĐ-CP. Chọn mỗi mục: app lập, đính kèm văn bản có sẵn (ghi số, ngày, bản gốc/sao), hoặc không áp dụng (phải ghi lý do). Danh mục quyết định app tạo những biểu mẫu nào.', loc, ds));
  }
  function apMacDinh() {
    const ap = (m, key) => { const st = S.d.danh_muc[key] || {}; S.d.danh_muc[key] = Object.assign({so_ngay: '', ban: key.startsWith('X.') ? 'sao' : 'goc', dien_tu: true, so_trang: '', ghi_chu: ''}, st, {trang_thai: m.mac_dinh, ly_do: st.ly_do || m.ly_do || ''}); };
    S.init.danh_muc.pl7.forEach(nh => nh.muc.forEach(m => ap(m, m.so))); S.init.danh_muc.pl10.forEach(m => ap(m, 'X.' + m.so)); doi();
  }

  // ---------- 2. Thong tin ----------
  const LOAI_CT = ['Công trình hạ tầng kỹ thuật', 'Công trình giao thông', 'Công trình dân dụng', 'Công trình công nghiệp', 'Công trình nông nghiệp và phát triển nông thôn', 'Công trình quốc phòng, an ninh'];
  const CAP_CT = ['Cấp đặc biệt', 'Cấp I', 'Cấp II', 'Cấp III', 'Cấp IV'];
  function chonLoaiCap() {                          // 2 o chon: loai + cap -> cong_trinh.loai_cap
    const c = S.d.cong_trinh;
    const ghep = () => { c.loai_cap = [c.loai, c.cap && c.cap.replace(/^Cấp/, 'cấp')].filter(Boolean).join(', '); doi(); };
    const sel = (id, k, ds, nhan) => {
      const s = el('select', {id, class: 'ct-in', onchange: (e) => { c[k] = e.target.value; ghep(); }}, el('option', {value: '', text: '— Chọn ' + nhan + ' —'}), ds.map(v => el('option', {value: v, text: v})));
      s.value = c[k] || ''; return s;
    };
    const cu = !c.loai && !c.cap && c.loai_cap ? el('span', {class: 'goi', text: 'Đang ghi: ' + c.loai_cap + ' — chọn lại để thay'}) : null;
    return el('div', {class: 'ct-f'}, el('label', {for: 'f-ct-loai', text: 'Loại, cấp công trình'}),
      el('div', {class: 'ct-hang', style: 'margin:0;flex-wrap:wrap'}, sel('f-ct-loai', 'loai', LOAI_CT, 'loại'), sel('f-ct-cap', 'cap', CAP_CT, 'cấp')),
      el('span', {class: 'goi', text: 'Chiếu sáng công cộng thuộc công trình hạ tầng kỹ thuật. Cấp đặc biệt, cấp I: bảo hành tối thiểu 24 tháng.'}), cu);
  }
  async function danhBa() { return (await HC.IDB.get('ct_danhba')) || []; }
  function veTT(M) {
    const ct = (p, n, o) => truong('cong_trinh.' + p, n, o);
    const fs1 = el('fieldset', {class: 'ct-fs'}, el('legend', {text: 'Công trình'}), el('div', {class: 'ct-grid'},
      ct('ten', 'Tên công trình', {full: true}), ct('dia_diem', 'Địa điểm xây dựng (phường/xã mới)'), ct('dia_danh', 'Địa danh ghi ngày tháng', {goi: 'vd TP. Hồ Chí Minh'}),
      chonLoaiCap(), ct('qd_duyet', 'Số, ngày QĐ phê duyệt dự án/BCKTKT', {ph: '123/QĐ-UBND ngày 01/6/2026'}), ct('goi_thau', 'Tên gói thầu (in ở bìa, tuỳ chọn)'),
      ct('ngay_khoi_cong', 'Ngày khởi công', {loai: 'date'}), ct('ngay_hoan_thanh', 'Ngày hoàn thành thi công', {loai: 'date'}),
      ct('ngay_nt_hoan_thanh', 'Ngày nghiệm thu hoàn thành', {loai: 'date'}), ct('bao_hanh_thang', 'Thời gian bảo hành (tháng)', {so: true, goi: 'Bảo hành công trình theo hợp đồng; không ít hơn mức tối thiểu NĐ 207'}),
      ct('bao_hanh_tb', 'Bảo hành thiết bị theo hợp đồng (tuỳ chọn)', {ph: 'đèn LED 60 tháng'})));
    const fs2 = el('fieldset', {class: 'ct-fs'}, el('legend', {text: 'Hợp đồng thi công'}), el('div', {class: 'ct-grid'},
      truong('hop_dong.so', 'Số hợp đồng'), truong('hop_dong.ngay', 'Ngày ký', {loai: 'date'}), truong('hop_dong.gia_tri', 'Giá trị hợp đồng (đồng)', {so: true})));
    const fs3 = el('fieldset', {class: 'ct-fs'}, el('legend', {text: 'Các bên và người ký'}));
    const BEN = ['chu_dau_tu', 'giam_sat', 'thi_cong', 'thau_phu', 'thiet_ke', 'quan_ly'];
    BEN.forEach(b => {
      const g = el('div', {class: 'ct-grid'}, truong('ben.' + b + '.ten', 'Tên đơn vị', {full: true}),
        truong('ben.' + b + '.dai_dien', 'Người đại diện theo pháp luật / được ủy quyền'), truong('ben.' + b + '.chuc_vu', 'Chức vụ'));
      if (S.init.truc_tiep[b]) g.append(truong('ben.' + b + '.nguoi_nt', S.init.truc_tiep[b] + ' (ký BB nghiệm thu công việc)'), truong('ben.' + b + '.chuc_vu_nt', 'Chức vụ người trực tiếp'));
      if (S.init.nguoi_2[b]) g.append(truong('ben.' + b + '.' + S.init.nguoi_2[b][0], S.init.nguoi_2[b][1] + ' (ký BB nghiệm thu hoàn thành)'));
      if (b === 'thi_cong') g.append(truong('ben.thi_cong.nguoi_lap', 'Người lập bản vẽ hoàn công'));
      const h = el('h4', {}, S.init.ten_ben[b],
        el('button', {class: 'btn ghost small', type: 'button', text: 'Chọn từ danh bạ', onclick: async () => chonDanhBa(b)}),
        el('button', {class: 'btn ghost small', type: 'button', text: 'Lưu vào danh bạ', onclick: async () => {
          const x = S.d.ben[b]; if (!x.ten) return alert('Nhập tên đơn vị trước');
          const ds = (await danhBa()).filter(y => !(y.ten === x.ten && y.dai_dien === x.dai_dien)); ds.unshift(JSON.parse(JSON.stringify(x))); await HC.IDB.set('ct_danhba', ds.slice(0, 60)); alert('Đã lưu "' + x.ten + '" vào danh bạ');
        }}));
      const box = el('div', {class: 'ct-ben'}, h, g);
      if (b === 'thau_phu') {
        const x = S.d.ben.thau_phu = S.d.ben.thau_phu || Object.assign({}, S.init.moi.ben.thau_phu); const cb = el('input', {type: 'checkbox', id: 'f-tp-co'}); cb.checked = !!x.co;
        g.hidden = !cb.checked; h.querySelectorAll('button').forEach(bt => { bt.hidden = !cb.checked; });
        cb.addEventListener('change', () => { x.co = cb.checked; g.hidden = !cb.checked; h.querySelectorAll('button').forEach(bt => { bt.hidden = !cb.checked; }); doi(); });
        box.insertBefore(el('label', {class: 'ct-chk', for: 'f-tp-co'}, cb, 'Có nhà thầu phụ tham gia thi công (ký BB nghiệm thu công việc theo điểm c khoản 5 Điều 22; khung tên bản vẽ hoàn công dùng Mẫu dấu 2)'), g);
      }
      if (b === 'thiet_ke') {
        const x = S.d.ben.thiet_ke; const cb = el('input', {type: 'checkbox', id: 'f-tk-co'}); cb.checked = x.co !== false;
        const ly = truong('ben.thiet_ke.ly_do_khong', 'Lý do không có nhà thầu thiết kế ký (bắt buộc khi bỏ)', {full: true}); ly.hidden = cb.checked;
        cb.addEventListener('change', () => { x.co = cb.checked; ly.hidden = cb.checked; doi(); });
        box.insertBefore(el('label', {class: 'ct-chk', for: 'f-tk-co'}, cb, 'Nhà thầu thiết kế ký biên bản nghiệm thu hoàn thành (khoản 6 Điều 24)'), g); g.append(ly);
      }
      fs3.append(box);
    });
    const cc = el('textarea', {id: 'f-can_cu', rows: 6}); cc.value = (S.d.can_cu || []).join('\n');
    cc.addEventListener('input', () => { S.d.can_cu = cc.value.split('\n').map(s => s.trim()).filter(Boolean); doi(); });
    const fs4 = el('fieldset', {class: 'ct-fs'}, el('legend', {text: 'Căn cứ nghiệm thu'}), el('div', {class: 'ct-f'}, el('label', {for: 'f-can_cu', text: 'Mỗi dòng một căn cứ (dùng {cong_trinh.qd_duyet}, {hop_dong.so}… để lấy theo thông tin ở trên)'}), cc));
    M.append(the('Thông tin công trình', 'Dùng để điền mọi biểu mẫu. Ô viền đỏ là ô biểu mẫu cần mà còn trống.', fs1, fs2, fs3, fs4));
  }
  async function chonDanhBa(b) {
    const ds = await danhBa(); if (!ds.length) return alert('Danh bạ trống — nhập đơn vị rồi bấm "Lưu vào danh bạ".');
    const sh = el('div', {class: 'ct-sheet', role: 'dialog', 'aria-modal': 'true', 'aria-label': 'Chọn từ danh bạ'});
    const dong = () => { sh.remove(); document.removeEventListener('keydown', esc); };
    const esc = (e) => { if (e.key === 'Escape') dong(); };
    document.addEventListener('keydown', esc);
    sh.append(el('div', {class: 'ct-hang', style: 'justify-content:space-between'}, el('b', {text: 'Chọn đơn vị cho: ' + S.init.ten_ben[b]}), el('button', {class: 'btn ghost small', type: 'button', text: '✕ Đóng', onclick: dong})));
    ds.forEach(x => sh.append(el('div', {class: 'ct-hang'}, el('button', {class: 'btn ghost', type: 'button', style: 'text-align:left;flex:1', onclick: () => {
      const giu = {co: S.d.ben[b].co, ly_do_khong: S.d.ben[b].ly_do_khong};
      S.d.ben[b] = Object.assign({}, S.init.moi.ben[b], JSON.parse(JSON.stringify(x)), giu); doi(); dong(); veMain();   // SAO CHEP vao cong trinh
    }}, x.ten + (x.dai_dien ? ' — ' + x.dai_dien : '')))));
    document.body.append(sh); sh.querySelector('button').focus();
  }

  // ---------- 3. Khoi luong & vat tu ----------
  const so = (v) => (v == null || v === '' ? '' : String(v).replace('.', ','));
  const docSo = (s) => { s = String(s || '').trim(); if (!s) return null; if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) s = s.replace(/\./g, '').replace(',', '.'); else s = s.replace(',', '.'); const n = Number(s); return isFinite(n) ? n : null; };
  function oTbl(x, k, nhan, laSo) {
    const i = el('input', {'aria-label': nhan, inputmode: laSo ? 'decimal' : null}); i.value = laSo ? so(x[k]) : (x[k] || '');
    i.addEventListener('change', () => { x[k] = laSo ? docSo(i.value) : i.value; if (laSo) i.value = so(x[k]); doi(); });
    return i;
  }
  function veKL(M) {
    const f = el('input', {type: 'file', accept: '.xlsx,.xlsm,.xls', hidden: true, onchange: docDuToan});
    const tb = el('tbody');
    S.d.kl.forEach((x, i) => {
      const xoa = el('button', {class: 'xoa', type: 'button', 'aria-label': 'Xoá dòng ' + (x.noi_dung || i + 1), text: '✕', onclick: () => {
        if (S.d.dot.some(d => d.dong && d.dong[x.id] != null) && !confirm('Dòng này đã dùng trong đợt nghiệm thu. Xoá vẫn bỏ khỏi các đợt?')) return;
        S.d.kl.splice(i, 1); S.d.dot.forEach(d => { if (d.dong) delete d.dong[x.id]; }); doi(); veMain(); }});
      if (x.nhom) tb.append(el('tr', {class: 'nhom'}, el('td', {'data-l': 'STT'}, oTbl(x, 'stt', 'STT')), el('td', {class: 'w', colspan: 4}, oTbl(x, 'noi_dung', 'Tên nhóm')), el('td', {}, xoa)));
      else tb.append(el('tr', {}, el('td', {'data-l': 'STT'}, oTbl(x, 'stt', 'STT')), el('td', {class: 'w', 'data-l': 'Nội dung'}, oTbl(x, 'noi_dung', 'Nội dung công việc')),
        el('td', {'data-l': 'Đơn vị'}, oTbl(x, 'dv', 'Đơn vị')), el('td', {class: 'n', 'data-l': 'KL thiết kế'}, oTbl(x, 'kl_tk', 'KL thiết kế', true)),
        el('td', {class: 'n', 'data-l': 'KL thực tế'}, oTbl(x, 'kl_tt', 'KL thực tế (trống = thiết kế)', true)), el('td', {}, xoa)));
    });
    const bang = el('div', {class: 'ct-tbl'}, el('table', {}, el('thead', {}, el('tr', {}, ...['STT', 'Nội dung công việc', 'Đơn vị', 'KL thiết kế', 'KL thực tế', ''].map(t => el('th', {text: t})))), tb));
    const them = (nhom) => { S.d.kl.push(nhom ? {id: Math.random().toString(16).slice(2, 14), nguon: 'tay', nhom: true, stt: '', noi_dung: ''} : {id: Math.random().toString(16).slice(2, 14), nguon: 'tay', stt: '', noi_dung: '', dv: '', kl_tk: null, kl_tt: null}); doi(); veMain(); };
    M.append(the('Khối lượng', 'Nhập từ file dự toán/bảng giá hợp đồng (.xlsx, .xlsm, .xls) rồi sửa tay; KL thực tế để trống = bằng thiết kế. Nhập lại file vẫn giữ các đợt nghiệm thu đã gắn.',
      el('div', {class: 'ct-hang'}, el('button', {class: 'btn', type: 'button', text: 'Nhập file dự toán…', onclick: () => f.click()}), f,
        el('button', {class: 'btn ghost small', type: 'button', text: 'Dán từ Excel…', onclick: danExcel}),
        el('button', {class: 'btn ghost small', type: 'button', text: '+ Dòng', onclick: () => them(false)}), el('button', {class: 'btn ghost small', type: 'button', text: '+ Nhóm', onclick: () => them(true)})),
      el('div', {id: 'ctDt'}), S.d.kl.length ? bang : el('p', {class: 'sub', text: 'Chưa có khối lượng.'})));
    if (S.dt) veDt();
    veVatLieu(M);
  }
  async function docDuToan(e) {
    const f = e.target.files[0]; e.target.value = ''; if (!f) return;
    if (!HC.ready()) return alert('Bộ xử lý chưa sẵn sàng, chờ một chút rồi chọn lại.');
    const box = $('ctDt'); box.textContent = 'Đang đọc ' + f.name + '…';
    try {
      const r = nhanJS(await goi('dt_doc', {ten: f.name}, await f.arrayBuffer()));
      S.dt = {ten: f.name, sheet: r.sheet, loi: r.loi, chon: Math.max(0, r.sheet.findIndex(s => s.doan))}; veDt();
    } catch (err) { box.textContent = ''; box.append(el('div', {class: 'err', role: 'alert', text: err.message})); }
  }
  function veDt() {
    const box = $('ctDt'); if (!box || !S.dt) return; box.textContent = '';
    const sh = S.dt.sheet[S.dt.chon]; const g = sh.doan || {cot: {}, dong_dau: 0};
    S.dt.cot = S.dt.cot && S.dt.chonCu === S.dt.chon ? S.dt.cot : Object.assign({}, g.cot); S.dt.dong_dau = S.dt.chonCu === S.dt.chon ? S.dt.dong_dau : g.dong_dau; S.dt.chonCu = S.dt.chon;
    const ss = el('select', {class: 'ct-in', id: 'ctDtSh', onchange: (e) => { S.dt.chon = +e.target.value; veDt(); }}, S.dt.sheet.map((s, i) => el('option', {value: i, text: s.ten + (s.doan ? '' : ' (không thấy tiêu đề)')}))); ss.value = S.dt.chon;
    const ncot = Math.max(sh.so_cot || 0, ...sh.mau.map(r => r.length), 1);
    const tenCot = (i) => { let t = ''; i += 1; while (i > 0) { const m = (i - 1) % 26; t = String.fromCharCode(65 + m) + t; i = Math.floor((i - 1) / 26); } return t; };
    const chonCot = (k, nhan) => { const s = el('select', {class: 'ct-in', 'aria-label': 'Cột ' + nhan, onchange: (e) => { S.dt.cot[k] = e.target.value === '' ? -1 : +e.target.value; }},
      el('option', {value: '', text: '(không có)'}), Array.from({length: ncot}, (_, i) => el('option', {value: i, text: 'Cột ' + tenCot(i)}))); s.value = S.dt.cot[k] != null && S.dt.cot[k] >= 0 ? S.dt.cot[k] : ''; return el('div', {class: 'ct-f'}, el('label', {text: nhan}), s); };
    const dd = el('input', {class: 'ct-in', type: 'number', min: 1, value: S.dt.dong_dau + 1, onchange: (e) => { S.dt.dong_dau = Math.max(0, (+e.target.value || 1) - 1); }});
    const xem = el('div', {class: 'ct-tbl ct-xemdt'}, el('table', {}, el('thead', {}, el('tr', {}, el('th', {text: ''}), Array.from({length: ncot}, (_, j) => el('th', {text: tenCot(j)})))),
      el('tbody', {}, sh.mau.slice(0, 14).map((r, i) => el('tr', {class: i === S.dt.dong_dau ? 'nhom' : null}, el('td', {text: String(i + 1)}), Array.from({length: ncot}, (_, j) => el('td', {text: r[j] || ''})))))));
    box.append(el('fieldset', {class: 'ct-fs'}, el('legend', {text: 'Nhập từ ' + S.dt.ten}),
      S.dt.loi && S.dt.loi.length ? el('div', {class: 'err', role: 'alert', text: S.dt.loi.join(' · ')}) : null,
      el('div', {class: 'ct-grid'}, el('div', {class: 'ct-f'}, el('label', {for: 'ctDtSh', text: 'Sheet'}), ss), el('div', {class: 'ct-f'}, el('label', {text: 'Dòng dữ liệu đầu tiên'}), dd),
        chonCot('stt', 'STT'), chonCot('ma', 'Mã hiệu'), chonCot('noi_dung', 'Nội dung công việc'), chonCot('dv', 'Đơn vị'), chonCot('kl', 'Khối lượng')),
      el('p', {class: 'sub', text: 'Xem nhanh 14 dòng đầu (dòng tô đậm = dòng dữ liệu đầu tiên):'}), xem,
      el('div', {class: 'ct-hang'}, el('button', {class: 'btn', type: 'button', text: S.d.kl.length ? 'Nhập (giữ đợt đã gắn)' : 'Nhập', onclick: async (e) => {
        if (S.dt.cot.noi_dung == null || S.dt.cot.noi_dung < 0) return alert('Chọn cột "Nội dung công việc".');
        e.currentTarget.disabled = true;
        try {
          const r = nhanJS(await goi('dt_nhap', {sheet: sh.ten, cot: S.dt.cot, dong_dau: S.dt.dong_dau, cu: S.d.kl}));
          const ids = new Set(r.kl.map(x => x.id)); const mat = S.d.dot.reduce((n, d) => n + Object.keys(d.dong || {}).filter(k => !ids.has(k)).length, 0);
          const bo = S.d.kl.filter(x => !ids.has(x.id) && (x.noi_dung || '').trim());
          if (bo.length && !confirm(bo.length + ' dòng hiện có không còn trong file mới và sẽ bị bỏ:\n- ' + bo.slice(0, 8).map(x => x.noi_dung).join('\n- ') + (bo.length > 8 ? '\n…' : '') + '\n\n(Dòng thêm tay được giữ lại.) Tiếp tục nhập?')) { e.currentTarget.disabled = false; return; }
          S.d.kl = r.kl; S.d.dot.forEach(d => { Object.keys(d.dong || {}).forEach(k => { if (!ids.has(k)) delete d.dong[k]; }); });
          S.dt = null; doi(); veMain(); if (mat) alert(mat + ' dòng của các đợt nghiệm thu không còn trong file mới — đã bỏ khỏi đợt, anh kiểm lại mục Đợt nghiệm thu.');
        } catch (err) { alert(err.message); e.currentTarget.disabled = false; }
      }}), el('button', {class: 'btn ghost small', type: 'button', text: 'Huỷ', onclick: () => { S.dt = null; veMain(); }}))));
  }
  function danExcel() {
    const sh = el('div', {class: 'ct-sheet', role: 'dialog', 'aria-modal': 'true', 'aria-label': 'Dán khối lượng từ Excel'});
    const ta = el('textarea', {class: 'ct-in', id: 'ctDan', placeholder: 'Dán các cột: STT ⇥ Nội dung ⇥ Đơn vị ⇥ KL thiết kế [⇥ KL thực tế]'});
    const dong = () => sh.remove();
    sh.append(el('div', {class: 'ct-f'}, el('label', {for: 'ctDan', text: 'Chọn vùng trong Excel (STT, Nội dung, Đơn vị, KL thiết kế, [KL thực tế]) → Ctrl+C → dán vào đây'}), ta),
      el('div', {class: 'ct-hang'}, el('button', {class: 'btn', type: 'button', text: 'Thêm vào bảng', onclick: () => {
        let n = 0;
        ta.value.split(/\r?\n/).forEach(l => { const c = l.split('\t'); if (!c.join('').trim()) return;
          const x = {id: Math.random().toString(16).slice(2, 14), nguon: 'tay', stt: (c[0] || '').trim(), noi_dung: (c[1] || '').trim(), dv: (c[2] || '').trim(), kl_tk: docSo(c[3]), kl_tt: docSo(c[4])};
          if (!x.noi_dung) return; if (!x.dv && x.kl_tk == null) { x.nhom = true; } S.d.kl.push(x); n++; });
        dong(); doi(); veMain(); alert('Đã thêm ' + n + ' dòng');
      }}), el('button', {class: 'btn ghost small', type: 'button', text: 'Huỷ', onclick: dong})));
    sh.addEventListener('keydown', (e) => { if (e.key === 'Escape') dong(); });
    document.body.append(sh); ta.focus();
  }
  function veVatLieu(M) {
    const ds = el('div');
    S.d.vat_lieu.forEach((lo, i) => {
      lo.dong = lo.dong || [];
      const tb = el('tbody');
      lo.dong.forEach((x, j) => tb.append(el('tr', {}, el('td', {class: 'w', 'data-l': 'Tên, chủng loại'}, oTbl(x, 'ten', 'Tên, chủng loại')), el('td', {'data-l': 'Xuất xứ'}, oTbl(x, 'xuat_xu', 'Xuất xứ')),
        el('td', {'data-l': 'Đơn vị'}, oTbl(x, 'dv', 'Đơn vị')), el('td', {class: 'n', 'data-l': 'Khối lượng'}, oTbl(x, 'kl', 'Khối lượng', true)), el('td', {'data-l': 'Số sê-ri / lô'}, oTbl(x, 'seri', 'Số sê-ri / lô')),
        el('td', {}, el('button', {class: 'xoa', type: 'button', 'aria-label': 'Xoá dòng vật tư', text: '✕', onclick: () => { lo.dong.splice(j, 1); doi(); veMain(); }})))));
      ds.append(el('div', {class: 'ct-dot'}, el('header', {}, el('b', {text: 'Lô ' + (i + 1)}), el('button', {class: 'btn ghost small', type: 'button', text: 'Xoá lô', onclick: () => { if (confirm('Xoá lô ' + (i + 1) + '?')) { S.d.vat_lieu.splice(i, 1); doi(); veMain(); } }})),
        el('div', {class: 'ct-grid'}, truong('vat_lieu.' + i + '.ten', 'Tên lô (vd Đèn LED 100W và cáp)', {full: true}), truong('vat_lieu.' + i + '.ngay', 'Ngày nghiệm thu', {loai: 'date'}), truong('vat_lieu.' + i + '.dia_diem', 'Địa điểm'),
          truong('vat_lieu.' + i + '.ket_luan', 'Kết luận', {full: true}), truong('vat_lieu.' + i + '.so_hieu', 'Số hiệu biên bản (tuỳ chọn)'),
          truong('vat_lieu.' + i + '.yeu_cau_khac', 'Các yêu cầu khác (nếu có; trống = "Không.")', {full: true})),
        el('div', {class: 'ct-tbl', style: 'margin-top:10px'}, el('table', {}, el('thead', {}, el('tr', {}, ...['Tên, chủng loại', 'Xuất xứ', 'Đơn vị', 'Khối lượng', 'Số sê-ri / lô', ''].map(t => el('th', {text: t})))), tb)),
        el('div', {class: 'ct-hang'}, el('button', {class: 'btn ghost small', type: 'button', text: '+ Vật tư', onclick: () => { lo.dong.push({ten: '', xuat_xu: '', dv: '', kl: null, seri: ''}); doi(); veMain(); }}))));
    });
    M.append(the('Vật liệu, thiết bị đầu vào', 'Mỗi lô → 1 Biên bản nghiệm thu vật liệu, sản phẩm, thiết bị trước khi đưa vào sử dụng (khoản 6 Điều 14 NĐ 207).', ds,
      el('button', {class: 'btn ghost small', type: 'button', text: '+ Lô vật tư', onclick: () => { S.d.vat_lieu.push({id: Math.random().toString(16).slice(2, 14), ngay: '', ten: '', dia_diem: '', ket_luan: 'Vật liệu, thiết bị đạt yêu cầu, đồng ý đưa vào sử dụng cho công trình.', dong: []}); doi(); veMain(); }})));
  }

  // ---------- 4. Dot nghiem thu ----------
  function tongDot(kid, tru) { return S.d.dot.reduce((s, d, i) => s + (i === tru ? 0 : Number((d.dong || {})[kid]) || 0), 0); }
  function veDot(M) {
    const lech = [];
    S.d.kl.filter(x => !x.nhom).forEach(x => { const tt = x.kl_tt != null ? x.kl_tt : x.kl_tk; const s = tongDot(x.id, -1); if (tt != null && Math.abs(s - tt) > 0.001) lech.push(x.noi_dung + ': đợt ' + so(+s.toFixed(3)) + ' / thực tế ' + so(tt)); });
    const ds = el('div');
    S.d.dot.forEach((d, i) => {
      d.dong = d.dong || {};
      const tb = el('tbody');
      S.d.kl.forEach(x => {
        if (x.nhom) { tb.append(el('tr', {class: 'nhom'}, el('td', {}), el('td', {class: 'w', colspan: 3, text: x.noi_dung}))); return; }
        const co = d.dong[x.id] != null; const cb = el('input', {type: 'checkbox', 'aria-label': 'Nghiệm thu đợt ' + (i + 1) + ': ' + x.noi_dung}); cb.checked = co;
        const con = () => { const tt = x.kl_tt != null ? x.kl_tt : x.kl_tk; return tt == null ? null : +(tt - tongDot(x.id, i)).toFixed(6); };
        const kl = el('input', {'aria-label': 'Khối lượng đợt ' + (i + 1) + ': ' + x.noi_dung, inputmode: 'decimal', disabled: !co}); kl.value = co ? so(d.dong[x.id]) : '';
        cb.addEventListener('change', () => { if (cb.checked) { d.dong[x.id] = Math.max(0, con() || 0); kl.disabled = false; kl.value = so(d.dong[x.id]); } else { delete d.dong[x.id]; kl.disabled = true; kl.value = ''; } doi(); });
        kl.addEventListener('change', () => { d.dong[x.id] = docSo(kl.value) || 0; kl.value = so(d.dong[x.id]); doi(); });
        tb.append(el('tr', {}, el('td', {}, cb), el('td', {class: 'w', 'data-l': 'Nội dung', text: x.noi_dung + (x.dv ? ' (' + x.dv + ')' : '')}),
          el('td', {class: 'n', 'data-l': 'Còn lại', text: so(con())}), el('td', {class: 'n', 'data-l': 'KL đợt này'}, kl)));
      });
      const kh = el('input', {type: 'checkbox', id: 'f-dot-kl-' + i}); kh.checked = !!d.khuat_lap; kh.addEventListener('change', () => { d.khuat_lap = kh.checked; doi(); });
      ds.append(el('div', {class: 'ct-dot'}, el('header', {}, el('b', {text: 'Đợt ' + (i + 1)}),
        el('span', {}, i > 0 ? el('button', {class: 'btn ghost small', type: 'button', 'aria-label': 'Đưa đợt ' + (i + 1) + ' lên', text: '↑', onclick: () => { [S.d.dot[i - 1], S.d.dot[i]] = [S.d.dot[i], S.d.dot[i - 1]]; doi(); veMain(); }}) : null,
          el('button', {class: 'btn ghost small', type: 'button', text: 'Xoá đợt', onclick: () => { if (confirm('Xoá đợt ' + (i + 1) + '?')) { S.d.dot.splice(i, 1); doi(); veMain(); } }}))),
        el('div', {class: 'ct-grid'}, truong('dot.' + i + '.ten_cong_viec', 'Tên công việc được nghiệm thu', {full: true}), truong('dot.' + i + '.ngay', 'Ngày nghiệm thu', {loai: 'date'}),
          truong('dot.' + i + '.dia_diem', 'Địa điểm nghiệm thu'), truong('dot.' + i + '.gio_bat_dau', 'Giờ bắt đầu', {ph: '8 giờ 00'}), truong('dot.' + i + '.gio_ket_thuc', 'Giờ kết thúc', {ph: '10 giờ 00'}),
          truong('dot.' + i + '.ket_luan', 'Kết luận nghiệm thu', {full: true, loai: 'textarea', dong: 2}), truong('dot.' + i + '.so_hieu', 'Số hiệu biên bản (tuỳ chọn)'),
          truong('dot.' + i + '.so_de_nghi', 'Số văn bản đề nghị nghiệm thu (tuỳ chọn)', {ph: '12/ĐN-CS'}), truong('dot.' + i + '.ngay_de_nghi', 'Ngày văn bản đề nghị (trống = ngày nghiệm thu)', {loai: 'date'}),
          truong('dot.' + i + '.ket_qua_tn', 'Kết quả thí nghiệm, đo kiểm làm căn cứ (tuỳ chọn)', {full: true, ph: 'Biên bản đo điện trở tiếp địa số … ngày …'})),
        el('label', {class: 'ct-chk', for: 'f-dot-kl-' + i}, kh, 'Công việc khuất lấp (mương cáp, ống bảo vệ, móng trụ, cọc tiếp địa…) — ghi "nghiệm thu trước khi lấp"'),
        S.d.kl.length ? el('div', {class: 'ct-tbl'}, el('table', {}, el('thead', {}, el('tr', {}, ...['', 'Công việc', 'Còn lại', 'KL đợt này'].map(t => el('th', {text: t})))), tb)) : el('p', {class: 'sub', text: 'Nhập khối lượng ở mục 3 trước.'})));
    });
    M.append(the('Đợt nghiệm thu công việc', 'Mỗi đợt → 1 Văn bản đề nghị nghiệm thu + 1 Biên bản nghiệm thu công việc xây dựng (Điều 22). Ngày nghiệm thu phải nằm trong khoảng khởi công – nghiệm thu hoàn thành.',
      el('div', {class: 'ct-sum' + (lech.length ? ' lech' : ''), role: 'status', text: S.d.kl.length ? (lech.length ? 'Σ khối lượng các đợt chưa khớp thực tế ở ' + lech.length + ' dòng: ' + lech.slice(0, 3).join('; ') + (lech.length > 3 ? '…' : '') : 'Σ khối lượng các đợt khớp khối lượng thực tế.') : 'Chưa có khối lượng.'}),
      ds, el('button', {class: 'btn ghost small', type: 'button', text: '+ Đợt nghiệm thu', onclick: () => {
        S.d.dot.push({id: Math.random().toString(16).slice(2, 14), ngay: '', ten_cong_viec: '', dia_diem: S.d.cong_trinh.dia_diem || '', gio_bat_dau: '8 giờ 00', gio_ket_thuc: '10 giờ 00', khuat_lap: false,
          ket_luan: 'Chấp nhận nghiệm thu, đồng ý cho triển khai các công việc tiếp theo.', dong: {}}); doi(); veMain(); }})));
  }

  // ---------- 5. Nghiem thu hoan thanh ----------
  function dsDon(p, cot, nhan, moi) {
    const arr = lay(p) || []; const tb = el('tbody');
    arr.forEach((x, i) => tb.append(el('tr', {}, ...cot.map(([k, t]) => el('td', {class: k === 'noi_dung' ? 'w' : null, 'data-l': t}, oTbl(x, k, t))),
      el('td', {}, el('button', {class: 'xoa', type: 'button', 'aria-label': 'Xoá dòng', text: '✕', onclick: () => { arr.splice(i, 1); doi(); veMain(); }})))));
    return el('div', {}, el('h3', {text: nhan}), arr.length ? el('div', {class: 'ct-tbl'}, el('table', {}, el('thead', {}, el('tr', {}, ...cot.map(c => el('th', {text: c[1]})), el('th'))), tb)) : el('p', {class: 'sub', text: '(Không có)'}),
      el('button', {class: 'btn ghost small', type: 'button', text: '+ Dòng', onclick: () => { arr.push(Object.assign({}, moi)); dat(p, arr); veMain(); }}));
  }
  function cauMau(p, chu, nhan) {
    return el('button', {class: 'btn ghost small', type: 'button', text: nhan, onclick: () => {
      const cu = lay(p); if (cu && cu.trim() && !confirm('Thay nội dung đang có bằng câu mẫu?')) return; dat(p, chu); veMain();
      const i = document.querySelector('#vCT [data-p="' + p + '"]'); if (i) { i.focus(); i.setSelectionRange && i.setSelectionRange(chu.length, chu.length); } }});
  }
  function veHT(M) {
    const tt = (S.d.ton_tai || []).length;
    const pccc = truong('ht.pccc', 'Đánh giá sự phù hợp theo thiết kế đã thẩm định về phòng cháy và chữa cháy (điểm đ) — ghi rõ căn cứ', {full: true, loai: 'textarea', dong: 3});
    pccc.append(cauMau('ht.pccc', 'Công trình không thuộc danh mục dự án, công trình phải thẩm định thiết kế về phòng cháy và chữa cháy theo ', 'Câu mẫu "không thuộc danh mục" (ghi tiếp căn cứ)'));
    const kl = truong('ht.ket_luan', 'Kết luận nghiệm thu (điểm e)', {full: true, loai: 'textarea', dong: 2});
    if (tt) kl.append(cauMau('ht.ket_luan', 'Chấp nhận nghiệm thu có điều kiện hoàn thành công trình để đưa vào sử dụng.', 'Câu mẫu "nghiệm thu có điều kiện"'));
    M.append(the('Nghiệm thu hoàn thành công trình', 'Nội dung Biên bản nghiệm thu hoàn thành (khoản 5 Điều 24 NĐ 207). Mỗi điều kiện ghi rõ số, ngày tài liệu chứng minh.',
      el('div', {class: 'ct-grid'}, truong('ht.doi_tuong', 'Tên hạng mục công trình, công trình được nghiệm thu — ghi cả quy mô (điểm a)', {full: true, ph: 'Hệ thống chiếu sáng tuyến …: 120 bộ đèn LED, 3 tủ điều khiển, 4.500 m cáp'}),
        truong('ht.dia_diem', 'Địa điểm nghiệm thu (trống = địa điểm công trình)', {full: true}),
        truong('ht.dk_a', 'a) Các công việc đã thi công đầy đủ theo hồ sơ thiết kế được phê duyệt', {full: true, loai: 'textarea', dong: 2}),
        truong('ht.dk_b', 'b) Nghiệm thu công việc, bộ phận, giai đoạn đầy đủ (trống = app tự tóm tắt các đợt nghiệm thu)', {full: true, loai: 'textarea', dong: 2}),
        truong('ht.dk_c', 'c) Kết quả thí nghiệm, kiểm tra, đo điện trở tiếp địa, cách điện, đóng điện chạy thử — ghi số, ngày biên bản', {full: true, loai: 'textarea', dong: 2, ph: 'Đạt — Biên bản đo điện trở tiếp địa số … ngày …; Biên bản đóng điện vận hành thử ngày …'}),
        truong('ht.dk_d', 'd) Tuân thủ quy định về PCCC, cứu nạn cứu hộ, bảo vệ môi trường và pháp luật chuyên ngành', {full: true, loai: 'textarea', dong: 2}),
        truong('ht.danh_gia', 'Sự phù hợp so với yêu cầu thiết kế, chỉ dẫn kỹ thuật, hợp đồng (điểm d)', {full: true, loai: 'textarea', dong: 2}),
        pccc, kl,
        tt ? truong('ht.pham_vi', 'Giới hạn phạm vi sử dụng công trình khi còn tồn tại (nếu có — khoản 3 Điều 24)', {full: true, ph: 'toàn tuyến, trừ các trụ …'}) : null),
      dsDon('thay_doi', [['noi_dung', 'Nội dung thay đổi thiết kế'], ['ly_do', 'Lý do'], ['van_ban', 'Văn bản chấp thuận/phê duyệt']], 'Danh mục các thay đổi thiết kế (PL VII mục III.1)', {noi_dung: '', ly_do: '', van_ban: ''}),
      dsDon('ton_tai', [['noi_dung', 'Nội dung tồn tại'], ['don_vi', 'Đơn vị khắc phục'], ['thoi_han', 'Thời hạn khắc phục']], 'Phụ lục các tồn tại cần sửa chữa, khắc phục — có tồn tại thì là nghiệm thu có điều kiện (khoản 3 Điều 24)', {noi_dung: '', don_vi: '', thoi_han: ''}),
      dsDon('ban_ve', [['so_hieu', 'Số hiệu bản vẽ'], ['ten', 'Tên bản vẽ'], ['ghi_chu', 'Ghi chú']], 'Danh mục bản vẽ hoàn công (PL VII mục III.2)', {so_hieu: '', ten: '', ghi_chu: ''})));
    const goiY = S.d.kl.filter(x => !x.nhom && x.kl_tt != null && x.kl_tk != null && Math.abs(x.kl_tt - x.kl_tk) > 0.001);
    if (goiY.length) M.lastChild.insertBefore(el('p', {class: 'sub', text: 'Gợi ý: ' + goiY.length + ' dòng có KL thực tế khác thiết kế (' + goiY.slice(0, 3).map(x => x.noi_dung).join('; ') + '…) — cân nhắc ghi vào danh mục thay đổi thiết kế.'}), M.lastChild.children[3]);
  }

  // ---------- 6. Bieu mau & khoi ----------
  function mauCan() {
    const can = new Set(['bia', 'danh_muc', 'danh_muc_ql', 'bb_ban_giao']);
    S.init.danh_muc.pl7.forEach(nh => nh.muc.forEach(m => { if ((S.d.danh_muc[m.so] || {}).trang_thai === 'app') (m.mau || []).forEach(x => can.add(x)); }));
    if (S.d.vat_lieu.length) can.add('bb_vat_lieu');
    return S.init.mau.mau.filter(m => can.has(m.id));
  }
  const TEN_KHOI = {quoc_hieu: 'Quốc hiệu, số hiệu, địa danh ngày tháng', tieu_de: 'Tiêu đề', cong_trinh: 'Tên công trình, địa điểm', thanh_phan: 'Thành phần ký', can_cu: 'Căn cứ nghiệm thu', bang: 'Bảng', chu_ky: 'Khối chữ ký', ket_luan: 'Kết luận', danh_gia: 'Đánh giá', noi_dung: 'Nội dung', kinh_gui: 'Kính gửi', thoi_gian: 'Thời gian, địa điểm', cong_viec: 'Tên công việc', doi_tuong: 'Đối tượng nghiệm thu', khung: 'Khung dấu bản vẽ hoàn công'};
  function tenKhoi(k) { return (TEN_KHOI[k.id] || (k.chu ? k.chu.split('\n')[0].replace(/\{[^}]*\}/g, '…').slice(0, 70) : k.dong ? k.dong.join(' ') : k.id)); }
  function riengCua(m) { const r = S.d.mau_rieng[m.id] = S.d.mau_rieng[m.id] || {base: m.id + '@' + m.version, an: [], thu_tu: m.khoi.map(k => k.id), sua: {}, them: []}; r.thu_tu = r.thu_tu && r.thu_tu.length ? r.thu_tu : m.khoi.map(k => k.id); return r; }
  function khoiDS(m, r) {
    const goc = Object.fromEntries(m.khoi.map(k => [k.id, k])); const them = Object.fromEntries((r.them || []).map(t => [t.id, Object.assign({loai: 'doan'}, t)]));
    const ids = r.thu_tu.filter(i => goc[i] || them[i]); m.khoi.forEach(k => { if (!ids.includes(k.id)) ids.push(k.id); }); (r.them || []).forEach(t => { if (!ids.includes(t.id)) ids.push(t.id); });
    return ids.map(i => goc[i] || them[i]);
  }
  function hopLeThuTu(m, ids) {
    const khoa = m.khoi.filter(k => k.khoa).map(k => k.id); if (JSON.stringify(ids.filter(i => khoa.includes(i))) !== JSON.stringify(khoa)) return false;
    const goc = new Set(m.khoi.map(k => k.id)), ky = m.khoi.find(k => k.loai === 'chu_ky');       // doan them khong dat sau khoi chu ky
    return !ky || !ids.slice(ids.indexOf(ky.id) + 1).some(i => !goc.has(i));
  }
  function veMau(M) {
    const ds = mauCan(); if (!ds.find(m => m.id === S.mauChon)) S.mauChon = (ds.find(m => m.id === 'bb_nt_hoan_thanh') || ds[0]).id;
    const m = S.init.mau.mau.find(x => x.id === S.mauChon); const r = riengCua(m); const khoi = khoiDS(m, r);
    const sel = el('select', {class: 'ct-in', id: 'ctMauSel', onchange: (e) => { S.mauChon = e.target.value; S.khoiChon = ''; veMain(); }}, ds.map(x => el('option', {value: x.id, text: x.ten}))); sel.value = m.id;
    const ul = el('ul', {class: 'ct-khoi', 'aria-label': 'Các khối của biểu mẫu'});
    khoi.forEach((k, i) => {
      const an = (r.an || []).includes(k.id); const ids = khoi.map(x => x.id);
      const doi2 = (j) => { const n = ids.slice(); [n[i], n[j]] = [n[j], n[i]]; return n; };
      const lenOK = i > 0 && hopLeThuTu(m, doi2(i - 1)), xuongOK = i < khoi.length - 1 && hopLeThuTu(m, doi2(i + 1));
      const doiCho = (j) => { r.thu_tu = doi2(j); doi(); S.khoiChon = k.id; veMain(); setTimeout(() => { const b = document.querySelector('#vCT .ct-khoi li.chon button[data-h="' + (j < i ? 'len' : 'xuong') + '"]'); if (b && !b.disabled) b.focus(); }, 0); };
      ul.append(el('li', {class: (an ? 'an ' : '') + (S.khoiChon === k.id ? 'chon' : '')},
        el('span', {class: 'ten', tabindex: '0', role: 'button', 'aria-label': 'Xem khối ' + tenKhoi(k) + ' trong bản xem trước', onclick: () => { S.khoiChon = k.id; veMain(); }, onkeydown: (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); S.khoiChon = k.id; veMain(); } }}, tenKhoi(k)),
        k.khoa ? el('span', {class: 'lk', title: 'Khối bắt buộc theo ' + (k.khoan_luat || []).join(', ') + ' — không ẩn, không để trống, giữ thứ tự', text: '🔒 ' + (k.khoan_luat || []).join(' ')}) : null,
        el('button', {type: 'button', 'data-h': 'len', 'aria-label': 'Đưa khối lên', title: lenOK ? 'Đưa lên' : 'Không đổi được: sai thứ tự tối thiểu của khối bắt buộc', disabled: !lenOK, text: '↑', onclick: () => doiCho(i - 1)}),
        el('button', {type: 'button', 'data-h': 'xuong', 'aria-label': 'Đưa khối xuống', title: xuongOK ? 'Đưa xuống' : 'Không đổi được: sai thứ tự tối thiểu của khối bắt buộc', disabled: !xuongOK, text: '↓', onclick: () => doiCho(i + 1)}),
        el('button', {type: 'button', 'aria-label': an ? 'Hiện khối' : 'Ẩn khối', title: k.khoa ? 'Khối bắt buộc — không ẩn được' : (an ? 'Hiện' : 'Ẩn'), disabled: !!k.khoa, text: an ? '🚫' : '👁', onclick: () => { r.an = an ? r.an.filter(x => x !== k.id) : (r.an || []).concat(k.id); doi(); veMain(); }}),
        el('button', {type: 'button', 'aria-label': 'Sửa chữ khối', title: k.chu != null ? 'Sửa chữ' : 'Khối này không có chữ để sửa', disabled: k.chu == null, text: '✎', onclick: () => suaKhoi(m, r, k)})));
    });
    const giay = el('div', {class: 'ct-giay', id: 'ctGiay', 'aria-label': 'Bản xem trước'}, 'Đang dựng bản xem trước…');
    const soDot = m.lap === 'moi_dot' ? S.d.dot.length : m.lap === 'moi_lo' ? S.d.vat_lieu.length : 0;
    const chonSo = soDot > 1 ? el('select', {class: 'ct-in', 'aria-label': 'Xem theo đợt/lô', onchange: (e) => { S.dotXem = +e.target.value; xemTruoc(m.id); }}, Array.from({length: soDot}, (_, i) => el('option', {value: i, text: (m.lap === 'moi_dot' ? 'Đợt ' : 'Lô ') + (i + 1)}))) : null;
    if (chonSo) chonSo.value = Math.min(S.dotXem, soDot - 1);
    M.append(the('Biểu mẫu & khối', 'Mỗi biểu mẫu dựng từ các khối. Ẩn, đổi thứ tự, sửa chữ, thêm đoạn văn — lưu là phần chỉnh riêng của công trình này, mẫu gốc vẫn cập nhật theo luật. Khối 🔒 mang nội dung bắt buộc theo Nghị định 207.',
      el('div', {class: 'ct-f'}, el('label', {for: 'ctMauSel', text: 'Biểu mẫu'}), sel),
      el('p', {class: 'sub', style: 'margin-top:6px', text: (m.phu_luc ? 'Theo ' + m.phu_luc : m.luat ? 'Mẫu tham khảo – nội dung theo ' + m.luat : 'Mẫu tham khảo') + (m.ghi_chu ? '. ' + m.ghi_chu : '')}),
      el('div', {class: 'ct-mau'}, el('div', {}, ul, el('div', {class: 'ct-hang'},
        el('button', {class: 'btn ghost small', type: 'button', text: '+ Đoạn văn', onclick: () => suaKhoi(m, r, {id: 'them' + Date.now().toString(36), chu: '', moi: true}, khoi)}),
        el('button', {class: 'btn ghost small', type: 'button', text: 'Về mẫu gốc', onclick: () => { if (confirm('Bỏ mọi chỉnh sửa của biểu mẫu này?')) { delete S.d.mau_rieng[m.id]; doi(); veMain(); } }}),
        el('button', {class: 'btn ghost small ct-xemdong', type: 'button', text: 'Xem trước', onclick: () => xemToanMan(m.id)}), chonSo)),
        el('div', {class: 'ct-xemw'}, giay))));
    xemTruoc(m.id);
  }
  const nhanBatBuoc = (chu) => String(chu || '').split('\n').filter(l => l.includes(':')).map(l => l.split(':')[0].replace(/\{[^}]*\}/g, '').trim()).filter(x => x.length > 3);
  function suaKhoi(m, r, k, khoi) {
    const t0 = (r.them || []).find(t => t.id === k.id);
    const sh = el('div', {class: 'ct-sheet', role: 'dialog', 'aria-modal': 'true', 'aria-label': k.moi ? 'Thêm đoạn văn' : 'Sửa chữ khối'});
    const ta = el('textarea', {class: 'ct-in', id: 'ctSuaK', rows: 8, placeholder: k.moi ? 'Nội dung đoạn văn bổ sung' : null});
    ta.value = k.moi ? '' : (r.sua || {})[k.id] != null ? r.sua[k.id] : (t0 || k).chu;
    const loi = el('p', {class: 'err', role: 'alert', hidden: true});
    const nhan = k.khoa ? nhanBatBuoc(k.chu) : [];
    const dong = () => sh.remove();
    sh.append(el('div', {class: 'ct-f'}, el('label', {for: 'ctSuaK', text: (k.moi ? 'Đoạn văn thêm (đặt trước khối chữ ký)' : 'Chữ của khối "' + tenKhoi(k) + '"') + ' — dùng {cong_trinh.ten}, {ben.chu_dau_tu.ten}, {dot.ngay|ngay_dai}… để lấy thông tin'}), ta,
      nhan.length ? el('span', {class: 'goi', text: '🔒 Phải giữ nguyên phần chữ theo luật: ' + nhan.map(x => '«' + x + '»').join(', ')}) : null), loi,
      el('div', {class: 'ct-hang'}, el('button', {class: 'btn', type: 'button', text: 'Lưu', onclick: () => {
        const v = ta.value;
        if ((k.khoa || k.moi) && !v.trim()) { loi.hidden = false; loi.textContent = k.moi ? 'Nhập nội dung đoạn văn.' : 'Khối bắt buộc không để trống được.'; return; }
        const mat = nhan.filter(x => !v.includes(x));
        if (mat.length) { loi.hidden = false; loi.textContent = 'Khối bắt buộc phải giữ nguyên phần chữ theo luật: «' + mat[0] + '». Chỉ sửa phần nội dung sau dấu hai chấm.'; return; }
        if (k.moi) {                                     // chi them vao mau rieng khi bam Luu
          r.them = (r.them || []).concat({id: k.id, chu: v});
          const ids = khoi.map(x => x.id); const ky = khoi.findIndex(x => x.loai === 'chu_ky'); ids.splice(ky < 0 ? ids.length : ky, 0, k.id); r.thu_tu = ids;
        } else if (t0) t0.chu = v; else { r.sua = r.sua || {}; r.sua[k.id] = v; }
        doi(); dong(); S.khoiChon = k.id; veMain();
      }}), t0 ? el('button', {class: 'btn ghost small', type: 'button', text: 'Xoá đoạn này', onclick: () => { r.them = r.them.filter(x => x.id !== k.id); r.thu_tu = r.thu_tu.filter(x => x !== k.id); doi(); dong(); veMain(); }}) : null,
      el('button', {class: 'btn ghost small', type: 'button', text: 'Huỷ', onclick: dong})));
    sh.addEventListener('keydown', (e) => { if (e.key === 'Escape') dong(); });
    document.body.append(sh); ta.focus();
  }
  async function xemTruoc(mid, dich) {
    const g = dich || $('ctGiay'); if (!g || !HC.ready()) return;
    try {
      const r = nhanJS(await goi('xem', {d: S.d, mau: mid, so: S.dotXem}));
      g.textContent = ''; const luoi = el('div', {class: 'g'}); let rTruoc = 0;
      r.o.sort((a, b) => a.r - b.r || a.c1 - b.c1).forEach(o => {
        if (o.r > rTruoc + 1 && rTruoc) luoi.append(el('div', {class: 'gap'})); rTruoc = o.r;
        const cls = ['o', o.dam && 'b', o.nghieng && 'i', o.gach && 'u', o.giua && 'c', (o.phai || o.so) && 'p', o.vien && 'v', S.khoiChon && o.khoi === S.khoiChon && 'hl'].filter(Boolean).join(' ');
        luoi.append(el('div', {class: cls, style: 'grid-row:' + o.r + ';grid-column:' + o.c1 + '/' + (o.c2 + 1), text: o.so ? so(+(+o.chu).toFixed(3)) : o.chu}));
      });
      g.append(luoi);
      if (r.canh_bao.length) g.prepend(el('p', {class: 'err', text: r.canh_bao.join(' · ')}));
      const hl = g.querySelector('.hl'); if (hl && !dich) hl.scrollIntoView({block: 'nearest'});
    } catch (e) { g.textContent = 'Không dựng được bản xem trước: ' + e.message; }
  }
  function xemToanMan(mid) {
    const w = el('div', {class: 'ct-full', role: 'dialog', 'aria-modal': 'true', 'aria-label': 'Bản xem trước biểu mẫu'});
    const g = el('div', {class: 'ct-giay'}, 'Đang dựng…'); const dong = () => w.remove();
    w.append(el('div', {class: 'dong'}, el('b', {text: 'Xem trước'}), el('button', {class: 'btn ghost small', type: 'button', text: '‹ Quay lại', onclick: dong})), g);
    w.addEventListener('keydown', (e) => { if (e.key === 'Escape') dong(); });
    document.body.append(w); w.querySelector('button').focus(); xemTruoc(mid, g);
  }

  // ---------- 7. Tao ho so ----------
  function nhayToi(t) {
    const m = mucCua(t); chonMuc(m);
    setTimeout(() => {
      let i = document.querySelector('#vCT [data-p="' + t + '"]');
      if (!i) { const [g, f] = [t.split('.')[0], t.split('.').slice(1).join('.')]; const re = new RegExp('^' + (g === 'lo' ? 'vat_lieu' : g) + '\\.\\d+\\.' + f.replace(/\./g, '\\.') + '$');
        const ds = [...document.querySelectorAll('#vCT [data-p]')].filter(x => re.test(x.dataset.p)); i = ds.find(x => !String(x.value).trim()) || ds[0]; }
      if (i) { i.scrollIntoView({block: 'center'}); i.focus(); }
    }, 30);
  }
  function veTao(M) {
    const k = S.kiem; const ds = el('ul', {class: 'ct-ds'});
    if (!k) ds.append(el('li', {class: 'th', text: 'Đang kiểm tra…'}));
    else {
      k.loi.forEach(l => ds.append(el('li', {class: 'loi'}, el('span', {text: '⛔ ' + l}), el('button', {class: 'btn ghost small', type: 'button', text: 'Sửa', onclick: () => chonMuc(mucLoi(l))}))));
      k.canh_bao.forEach(l => ds.append(el('li', {class: 'cb', text: '⚠ ' + l})));
      k.thieu.forEach(t => ds.append(el('li', {class: 'th'}, el('span', {}, el('b', {text: tenTruong(t.truong)}), ' — dùng ở ' + t.noi.join('; ')), el('button', {class: 'btn ghost small', type: 'button', text: 'Tới ô', onclick: () => nhayToi(t.truong)}))));
      if (!k.loi.length && !k.canh_bao.length && !k.thieu.length) ds.append(el('li', {class: 'cb', style: 'background:var(--ok-soft);color:var(--ok)', text: '✓ Đủ thông tin, không có lỗi.'}));
    }
    const chan = !!(k && k.loi.length);
    const st = el('span', {class: 'st', id: 'ctTaoSt', role: 'status', 'aria-live': 'polite'});
    M.append(the('Tạo hồ sơ', 'Excel: mỗi biểu mẫu 1 sheet (sửa tay được). PDF: in sẵn A4, chân trang "Trang x / y". Trường còn thiếu sẽ để dòng chấm "……" để điền tay.', ds,
      el('div', {class: 'ct-tao'}, el('button', {class: 'btn', type: 'button', id: 'ctTaoX', disabled: chan || S.ban, text: 'Tạo Excel', onclick: () => tao(false)}),
        el('button', {class: 'btn', type: 'button', id: 'ctTaoP', disabled: chan || S.ban, text: 'Tạo Excel + PDF', onclick: () => tao(true)}), st),
      chan ? el('p', {class: 'err', text: 'Sửa các lỗi ⛔ trước khi tạo hồ sơ.'}) : null));
  }
  function taiVe(buf, ten, kieu) {
    const a = el('a', {href: URL.createObjectURL(new Blob([buf], {type: kieu})), download: ten}); document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 60000);
  }
  async function tao(pdf) {
    if (S.ban) return;
    if (HC.ban && HC.ban()) { alert('Bộ xử lý đang bận ở tab khác (lập hồ sơ/sự cố/nhật ký). Chờ xong rồi bấm lại.'); return; } S.ban = true; HC.khoa(true); veMain();
    const st = () => $('ctTaoSt'); const ten = 'HO_SO_HOAN_THANH_' + (S.d.cong_trinh.ten || 'CONG_TRINH').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D').replace(/[^A-Za-z0-9]+/g, '_').slice(0, 60);
    try {
      if (st()) st().textContent = 'Đang dựng Excel…';
      const m = await goi('dung', {d: S.d}); const r = nhanJS(m);
      if (r.chan) { S.kiem = r; throw new Error('Còn lỗi chặn: ' + r.loi.join('; ')); }
      taiVe(m.xlsx, ten + '.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      HC.NK.them('Tạo hồ sơ công trình', S.d.cong_trinh.ten, r.sheet.length + ' biểu mẫu');
      if (pdf) {
        if (st()) st().textContent = 'Đang xuất PDF…';
        const p = await goi('pdf', {}); const rp = nhanJS(p);
        taiVe(p.pdf, ten + '.pdf', 'application/pdf');
        if (st()) st().textContent = 'Xong: ' + r.sheet.length + ' biểu mẫu, ' + rp.trang.reduce((s, x) => s + x[1], 0) + ' trang PDF' + (rp.canh_bao.length ? ' · lưu ý: ' + rp.canh_bao.slice(0, 2).join('; ') : '');
      } else if (st()) st().textContent = 'Xong: ' + r.sheet.length + ' biểu mẫu (Excel).';
    } catch (e) { if (st()) st().textContent = ''; alert('Không tạo được hồ sơ: ' + e.message); }
    finally { S.ban = false; HC.khoa(false); const x = $('ctTaoX'), p = $('ctTaoP'); const chan = !!(S.kiem && S.kiem.loi.length); if (x) x.disabled = chan; if (p) p.disabled = chan; }
  }

  // ---------- xuat / nhap / xoa ----------
  function xuatJSON() { taiVe(new TextEncoder().encode(JSON.stringify(S.d, null, 1)), 'cong_trinh_' + (S.d.cong_trinh.ten || S.d.id).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^A-Za-z0-9]+/g, '_').slice(0, 50) + '.json', 'application/json'); }
  async function nhapJSON(e) {
    const f = e.target.files[0]; e.target.value = ''; if (!f) return;
    if (f.size > 20 * 1024 * 1024) return alert('File quá lớn (> 20 MB).');
    try {
      const r = nhanJS(await goi('nap', {chuoi: await f.text()}));
      const d = r.d; if (S.ds.find(x => x.id === d.id) && !confirm('Đã có công trình này trên máy. Ghi đè bằng file nhập?')) d.id = Math.random().toString(16).slice(2, 14);
      S.d = d; S.rev0 = (await HC.IDB.get('ct:' + d.id) || {rev: 0}).rev || 0; d.rev = S.rev0; await luuNgay(); await HC.IDB.set('ct_cur', d.id); ve(); kiem();
    } catch (err) { alert('Không nhập được: ' + err.message); }
  }
  async function xoaCT() {
    if (!confirm('Xoá công trình "' + (S.d.cong_trinh.ten || '') + '" khỏi máy này? Không khôi phục được (trừ khi đã xuất JSON).')) return;
    const id = S.d.id; await HC.IDB.set('ct:' + id, null);
    S.ds = ((await HC.IDB.get('ct_ds')) || []).filter(x => x.id !== id); await HC.IDB.set('ct_ds', S.ds);
    if (bc) bc.postMessage({xoa: id});
    S.d = null; if (S.ds[0]) await moCT(S.ds[0].id); else ve();
  }

  // ---------- khoi dong ----------
  async function batDau() {
    const root = $('ctRoot'); root.textContent = 'Đang chờ bộ xử lý…';
    while (!HC.ready()) await new Promise(r => setTimeout(r, 300));
    try { if (navigator.storage && navigator.storage.persist) navigator.storage.persist(); } catch (e) {}
    try { S.init = nhanJS(await goi('init', {})); }
    catch (e) { root.textContent = 'Không khởi động được tab Công trình: ' + e.message; return; }
    S.ds = (await HC.IDB.get('ct_ds')) || [];
    const cur = await HC.IDB.get('ct_cur');
    if (cur && S.ds.find(x => x.id === cur)) await moCT(cur); else if (S.ds[0]) await moCT(S.ds[0].id); else ve();
  }
  window.CT.batDau = batDau; window.CT.__s = S;
  batDau();
})();
