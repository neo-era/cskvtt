/* Tab "Tài sản theo tủ" — Danh mục tài sản chiếu sáng theo từng tủ điều khiển. Nạp riêng khi mở tab.
   Lõi Python (src/dmts.py, dmts_web.py) chạy trong worker dùng chung; ở đây chỉ giao diện. File không gửi đi đâu. */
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
  const fmt = (v, d) => (v == null || v === '') ? '' : Number(v).toLocaleString('vi-VN', {maximumFractionDigits: d == null ? 1 : d});
  const S = {kieu: 'tu', mauK: {tu: null, phuong: null}, mau: null, ghiKieu: '', nguon: null, phuong: null, ten: '', co_gia: true, pham_vi: 'thu', chay: false, dung: false, kq: null, loi: null, tai: {}, cho: {}, tien: null};
  let seq = 0;

  // ---------- worker ----------
  function goi(k, arg, bufs) {
    return new Promise((res, rej) => {
      const id = ++seq; S.cho[id] = {res, rej};
      const msg = Object.assign({type: 'dmts', id, k, arg: JSON.stringify(arg || {})}, bufs || {});
      HC.worker.postMessage(msg, Object.values(bufs || {}));
    });
  }
  window.DMTS = {nhan(m) {
    if (m.type === 'dmtsstage') { tienDo(m); return; }
    const c = S.cho[m.id]; if (!c) return; delete S.cho[m.id];
    if (m.type === 'dmtsfail') c.rej(new Error(m.msg)); else c.res(m);
  }};
  const doc = (m) => { const r = JSON.parse(m.res); if (!r.ok) { const e = new Error(r.error || 'Lỗi không rõ'); e.duLieu = !!r.du_lieu; throw e; } return r; };

  // ---------- tên file ----------
  const sach = (s) => String(s || '').replace(/[\\/:*?"<>|\x00-\x1f]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 60);
  const goiY = () => {
    if (!S.phuong) return 'Danh mục';
    const q = [...new Set(S.phuong.map(p => (p.sheet.match(/\(([^)]+)\)/) || [])[1]).filter(Boolean))];
    return q.length ? q.join(' ') : 'Danh mục';
  };

  // ---------- khung ----------
  function ve() {
    const root = $('tsRoot'); root.textContent = '';
    root.append(el('section', {class: 'card ts-card'},
      el('h2', {text: 'Danh mục tài sản theo tủ'}),
      el('p', {class: 'sub', text: 'Lập "Danh mục tài sản kết cấu hạ tầng chiếu sáng đô thị đề nghị giao quản lý" cho từng tủ điều khiển theo mẫu Trung tâm QLGT&HTKT; số liệu là công thức trỏ về sheet phường của file nguồn. Xử lý ngay trên máy, file không gửi đi đâu.'}),
      buoc1(), buoc2(), buoc3()));
    const kq = el('section', {class: 'card ts-card', id: 'tsKq', 'aria-labelledby': 'tsKqH', hidden: !S.kq && !S.loi});
    root.append(kq);
    if (S.kq || S.loi) veKq();
  }
  function hop(id, nhan, goi_y, rec, onchon) {
    const f = el('input', {type: 'file', id: id + 'F', accept: '.xlsx', hidden: true, onchange: async (e) => {
      const x = e.target.files[0]; e.target.value = ''; if (!x) return;
      if (!/\.xlsx$/i.test(x.name)) { baoLoi('Chọn file Excel .xlsx (file "' + x.name + '" không phải .xlsx). File .xls/.xlsm: mở bằng Excel rồi lưu lại dạng .xlsx.'); return; }
      await onchon({name: x.name, buf: await x.arrayBuffer(), size: x.size, t: Date.now()});
    }});
    const ok = !!rec;
    return el('div', {class: 'base' + (ok ? ' ok' : '')},
      el('div', {}, el('b', {text: nhan}), ' ', el('span', {class: 'hint', text: goi_y}), el('br'),
        el('span', {class: 'hint', id: id + 'Ten', text: rec ? rec.name + (rec.ghi ? ' · ' + rec.ghi : '') : 'Chưa chọn'})),
      f, el('button', {class: 'btn ghost small ts-44', type: 'button', id: id + 'Btn', disabled: S.chay, onclick: () => f.click(), text: ok ? 'Đổi file' : 'Chọn file'}));
  }
  const KIEU = {tu: {nhan: 'Mỗi tủ 1 sheet', mo: 'mẫu "Danh muc tai san", kèm PDF theo phường', idb: 'dmts_mau'},
    phuong: {nhan: 'Mỗi phường 1 sheet', mo: 'mẫu chốt A4 ngang, các tủ xếp liền trong sheet phường, không xuất PDF', idb: 'dmts_mau_phuong'}};
  function doiKieu(k) {
    if (S.chay || S.kieu === k) return;
    S.kieu = k; S.mau = S.mauK[k]; S.kq = null; S.loi = null; S.ghiKieu = ''; ve();
    const b = document.querySelector('#tsKieu input[value="' + k + '"]'); if (b) b.focus();
  }
  function buoc1() {
    const kieu = el('div', {class: 'ts-kieu', id: 'tsKieu', role: 'radiogroup', 'aria-label': 'Kiểu biểu'},
      Object.entries(KIEU).map(([k, v]) => {
        const i = el('input', {type: 'radio', name: 'tsKieu', id: 'tsKieu_' + k, value: k, disabled: S.chay, onchange: () => doiKieu(k)}); i.checked = S.kieu === k;
        return el('label', {class: 'ts-kieu-o' + (S.kieu === k ? ' on' : ''), for: 'tsKieu_' + k}, i,
          el('span', {}, el('b', {text: v.nhan}), el('span', {class: 'hint', text: v.mo})));
      }));
    return el('div', {class: 'step'}, el('div', {class: 'num', text: '1'}), el('div', {},
      el('span', {class: 'lb', id: 'tsKieuL', text: 'Kiểu biểu'}), kieu,
      S.ghiKieu ? el('p', {class: 'ts-note', role: 'status', text: S.ghiKieu}) : null,
      el('span', {class: 'lb', text: 'Tệp nguồn', style: 'margin-top:12px'}),
      el('div', {class: 'adv', style: 'margin-top:0'},
        hop('tsMau', S.kieu === 'phuong' ? 'File mẫu chốt (mỗi phường 1 sheet)' : 'File mẫu Danh mục tài sản', '(.xlsx — trình duyệt tự nhớ)', S.mau, async (r) => {
          let k;
          try {                                   // kiểm mẫu ngay khi chọn: sai thì không nhớ; tự nhận kiểu mẫu
            for (let i = 0; i < 300 && !HC.ready(); i++) await new Promise(r_ => setTimeout(r_, 400));   // chờ bộ xử lý khởi động
            k = doc(await goi('kiem_mau', {}, {mau: r.buf.slice(0)})).kieu || 'tu';
          } catch (e) { baoLoi(e.message); return; }
          S.ghiKieu = k !== S.kieu ? 'File mẫu này là kiểu "' + KIEU[k].nhan + '" — đã chuyển kiểu biểu theo file mẫu.' : '';
          S.kieu = k; S.mauK[k] = r; S.mau = r; S.kq = null; S.loi = null; try { await HC.IDB.set(KIEU[k].idb, r); } catch (e) {} ve();
        }),
        hop('tsNguon', 'File Tách khối lượng phường/xã', '(CSTT .xlsx)', S.nguon, async (r) => {
          S.nguon = r; S.phuong = null; S.kq = null; S.loi = null; ve(); await xemNguon();
        }))));
  }
  function buoc2() {
    const opts = [el('option', {value: 'thu', text: 'Chạy thử 5 tủ đầu (kiểm nhanh)'}), el('option', {value: 'all', text: S.phuong ? 'Tất cả ' + S.phuong.length + ' phường — ' + S.phuong.reduce((a, p) => a + p.so_tu, 0) + ' tủ' : 'Tất cả phường'})];
    (S.phuong || []).forEach(p => opts.push(el('option', {value: 'p:' + p.sheet, text: p.sheet + ' — ' + p.so_tu + ' tủ'})));
    const sel = el('select', {id: 'tsPham', disabled: S.chay, onchange: (e) => { S.pham_vi = e.target.value; }}, opts); sel.value = S.pham_vi;
    if (sel.value !== S.pham_vi) { sel.value = 'thu'; S.pham_vi = 'thu'; }
    const ten = el('input', {type: 'text', id: 'tsTen', maxlength: 60, autocomplete: 'off', disabled: S.chay, placeholder: goiY(), 'aria-describedby': 'tsTenG'});
    ten.value = S.ten;
    const g = el('span', {class: 'hint', id: 'tsTenG'});
    const capNhat = () => { g.textContent = 'Tên file: Danh mục tài sản theo tủ - ' + (sach(ten.value) || goiY()) + '.xlsx'; };
    ten.addEventListener('input', () => { S.ten = ten.value; capNhat(); }); capNhat();
    const cb = el('input', {type: 'checkbox', id: 'tsGia', disabled: S.chay}); cb.checked = S.co_gia;
    const phuong = S.kieu === 'phuong';
    cb.addEventListener('change', () => { S.co_gia = cb.checked; });
    return el('div', {class: 'step'}, el('div', {class: 'num', text: '2'}), el('div', {},
      el('div', {class: 'row'},
        el('div', {}, el('label', {class: 'lb', for: 'tsPham', text: 'Phạm vi'}), sel),
        el('div', {}, el('label', {class: 'lb', for: 'tsTen', text: 'Tên bộ hồ sơ (gắn vào tên file)'}), ten, g)),
      phuong ? el('p', {class: 'hint', text: 'Cột đơn giá (S) và giá trị ước tính (T = số lượng × đơn giá) giữ như file mẫu chốt.'})
        : el('label', {class: 'ts-chk', for: 'tsGia'}, cb, 'Điền cột Nguyên giá ước tính (theo sheet "Bảng giá ước tính" của file mẫu)')));
  }
  function buoc3() {
    const san = S.mau && S.nguon && S.phuong && !S.chay;
    return el('div', {class: 'step'}, el('div', {class: 'num', text: '3'}), el('div', {},
      el('div', {class: 'ts-hang'},
        el('button', {class: 'btn ts-chay', type: 'button', id: 'tsChay', disabled: !san, onclick: chay, text: S.chay ? 'Đang lập…' : 'Lập danh mục tài sản'}),
        S.chay ? el('button', {class: 'btn ghost ts-44', type: 'button', id: 'tsDung', disabled: S.dung, onclick: () => { S.dung = true; $('tsDung').disabled = true; $('tsTD').textContent = 'Sẽ dừng khi xong bước đang chạy (bước lập biểu không cắt ngang được)…'; }, text: 'Dừng'}) : null),
      el('div', {class: 'ts-td', hidden: !S.chay}, el('progress', {id: 'tsBar', max: 100, value: 0, 'aria-label': 'Tiến độ lập danh mục'}),
        el('p', {class: 'hint', id: 'tsTD', role: 'status', 'aria-live': 'polite', text: S.tien || ''})),
      !S.mau || !S.nguon ? el('p', {class: 'hint', text: S.mau || !S.mauK[S.kieu === 'tu' ? 'phuong' : 'tu'] ? 'Chọn đủ 2 file ở bước 1.' : 'Chọn file mẫu cho kiểu "' + KIEU[S.kieu].nhan + '" ở bước 1.'}) : (!S.phuong ? el('p', {class: 'hint', id: 'tsDoc', text: 'Đang đọc file nguồn…'}) : null)));
  }
  function baoLoi(msg) { S.loi = msg; S.kq = null; ve(); const k = $('tsKq'); if (k) k.scrollIntoView({block: 'nearest'}); }

  async function xemNguon() {
    if (!HC.ready()) { setTimeout(xemNguon, 400); return; }
    try {
      const r = doc(await goi('xem', {}, {nguon: S.nguon.buf.slice(0)}));
      S.phuong = r.phuong; S.nguon.ghi = r.phuong.length + ' phường, ' + r.phuong.reduce((a, p) => a + p.so_tu, 0) + ' tủ';
      S.loi = null; ve();
    } catch (e) { S.nguon = null; baoLoi(e.message); }
  }

  // ---------- chạy ----------
  function tienDo(m) {
    const bar = $('tsBar'), t = $('tsTD'); if (!bar) return;
    if (m.da < 0) { t.textContent = m.sh; return; }
    bar.value = Math.round(5 + 35 * m.da / Math.max(1, m.tong));
    t.textContent = 'Đang lập biểu ' + m.da + '/' + m.tong + ' tủ — ' + m.sh;
  }
  const dat = (p, txt) => { const b = $('tsBar'), t = $('tsTD'); if (b) b.value = p; if (t) t.textContent = txt; S.tien = txt; };
  async function chay() {
    if (S.chay) return;
    if (HC.ban && HC.ban()) { const t = $('tsTD') || $('tsDoc'); alert('Bộ xử lý đang bận ở tab khác (lập hồ sơ / sự cố / nhật ký / công trình). Chờ xong rồi bấm lại.'); return; }
    S.chay = true; S.dung = false; S.kq = null; S.loi = null; S.tai = {}; HC.khoa(true); ve();
    const t0 = Date.now(); const tieuDe = document.title;
    try {
      const phuong = S.kieu === 'phuong';
      const arg = {kieu: S.kieu, ten: sach(S.ten) || goiY(), co_gia: S.co_gia, ten_nguon: S.nguon.name.replace(/\.xlsx$/i, ''),
        sheets: S.pham_vi.startsWith('p:') ? [S.pham_vi.slice(2)] : null, gioi_han: S.pham_vi === 'thu' ? 5 : null};
      dat(3, 'Đang đọc file…');
      const m = await goi('lap', arg, {mau: S.mau.buf.slice(0), nguon: S.nguon.buf.slice(0)});
      const r = doc(m);
      S.tai.xlsx = {ten: r.file, buf: m.xlsx, kieu: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'};
      S.kq = r; S.kq.pdf = [];
      const ph = Object.keys(r.bysheet);
      for (let i = 0; i < (phuong ? 0 : ph.length); i++) {                 // kiểu mỗi phường 1 sheet: không xuất PDF
        if (S.dung) break;
        dat(40 + Math.round(52 * i / ph.length), 'Đang in PDF phường ' + (i + 1) + '/' + ph.length + ' — ' + ph[i] + ' (' + r.bysheet[ph[i]] + ' biểu)');
        const mp = await goi('pdf', {sheet: ph[i]}); const rp = doc(mp);
        S.kq.pdf.push({sheet: ph[i], ten: rp.file, buf: mp.pdf, kiem: rp.kiem});
      }
      if (!S.dung) {
        dat(93, 'Đang lập báo cáo kết quả thực hiện…');
        const mb = await goi('bao_cao', {pdf: !phuong}); const rb = doc(mb);
        S.tai.bcx = {ten: rb.file + '.xlsx', buf: mb.xlsx, kieu: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'};
        if (mb.pdf) S.tai.bcp = {ten: rb.file + '.pdf', buf: mb.pdf, kieu: 'application/pdf'};
        if (S.kq.pdf.length > 1) { const mz = await goi('zip', {}); const rz = doc(mz); S.tai.zip = {ten: rz.file, buf: mz.zip, kieu: 'application/zip'}; }
      }
      S.kq.giay = Math.round((Date.now() - t0) / 1000); S.kq.dung = S.dung;
      try { HC.NK.them('Danh mục tài sản theo tủ', arg.ten, phuong ? r.so_tu + ' tủ / ' + r.so_bieu + ' sheet phường' : r.so_bieu + ' biểu'); } catch (e) {}
      if (document.hidden) document.title = '✓ Xong — ' + tieuDe;
    } catch (e) {
      S.kq = null; S.loi = (e.duLieu ? '' : 'Không lập được danh mục: ') + e.message;
    } finally {
      S.chay = false; HC.khoa(false); ve();
      const h = $('tsKqH'); if (h) { h.focus(); h.scrollIntoView({block: 'start', behavior: 'smooth'}); }
      document.addEventListener('visibilitychange', () => { if (!document.hidden) document.title = tieuDe; }, {once: true});
    }
  }

  // ---------- kết quả ----------
  function taiVe(f) {
    if (!f) return;
    // tên tải về bỏ dấu: Chrome bỏ qua thuộc tính download có chữ có dấu (ra tên "download")
    const ten = f.ten.normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D');
    const a = el('a', {href: URL.createObjectURL(new Blob([f.buf], {type: f.kieu})), download: ten}); document.body.append(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 60000);
    const t = $('tsDaTai'); if (t) t.textContent = 'Đã tải: ' + ten;
  }
  function veKq() {
    const K = $('tsKq'); K.textContent = ''; K.hidden = false;
    K.append(el('h2', {id: 'tsKqH', tabindex: '-1', text: 'Kết quả'}));
    if (S.loi) { K.append(el('div', {class: 'err ts-err', role: 'alert', text: S.loi})); return; }
    const r = S.kq;
    const soPh = Object.keys(r.bysheet).length, soTT = r.checks.length, phuong = r.kieu === 'phuong';
    K.append(el('div', {class: 'ts-hero'}, el('div', {}, el('b', {text: fmt(phuong ? r.so_tu : r.so_bieu, 0)}), phuong ? 'tủ' : 'biểu tủ'),
      el('div', {}, el('b', {text: String(soPh)}), phuong ? 'sheet phường' : 'phường'),
      el('div', {class: soTT ? 'canh' : ''}, el('b', {text: String(soTT)}), 'tồn tại'), el('div', {}, el('b', {text: r.giay + ' s'}), 'thời gian')));
    if (S.pham_vi === 'thu') K.append(el('p', {class: 'ts-note', text: 'Đây là bản chạy thử 5 tủ đầu — chọn phạm vi "Tất cả phường" để lập đủ hồ sơ.'}));
    if (r.dung) K.append(el('p', {class: 'ts-note', text: phuong ? 'Đã dừng: có file Excel, chưa có báo cáo.' : 'Đã dừng giữa chừng: chỉ có PDF ' + r.pdf.length + ' phường, chưa có báo cáo.'}));
    // đối chiếu tiêu chí
    const tc = r.tieu_chi.slice();
    const pdfDat = r.pdf.length && r.pdf.every(p => p.kiem.dat);
    const thieuPdf = Object.keys(r.bysheet).length - r.pdf.length;
    if (!phuong && (r.pdf.length || thieuPdf)) tc.push(['PDF đủ biểu, lặp tiêu đề bảng, không chữ bị cắt', pdfDat && !thieuPdf,
      thieuPdf ? 'thiếu PDF ' + thieuPdf + ' phường (đã dừng)' : r.pdf.filter(p => !p.kiem.dat).map(p => p.sheet).join(', ')]);
    const khong = tc.filter(x => !x[1]);
    K.append(el('h3', {text: 'Đối chiếu tiêu chí'}), el('ul', {class: 'ts-tc'}, tc.map(([ten, ok, gc]) =>
      el('li', {}, el('span', {class: 'pill ' + (ok ? 'ok' : 'bad'), text: ok ? 'Đạt' : 'Không'}), el('span', {}, ten, gc ? el('span', {class: 'hint', text: ' — ' + gc}) : null)))));
    // tải về
    K.append(el('h3', {text: 'Tải về'}));
    if (khong.length) K.append(el('p', {class: 'ts-note bad', role: 'alert', text: 'Có ' + khong.length + ' tiêu chí KHÔNG đạt — xem lại trước khi nộp hồ sơ.'}));
    K.append(el('div', {class: 'ts-dl'},
      el('button', {class: 'btn ts-44', type: 'button', onclick: () => taiVe(S.tai.xlsx), text: phuong ? 'Excel danh mục (' + r.so_bieu + ' sheet phường, ' + r.so_tu + ' tủ)' : 'Excel danh mục (' + r.so_bieu + ' biểu)'}),
      S.tai.zip ? el('button', {class: 'btn ghost ts-44', type: 'button', onclick: () => taiVe(S.tai.zip), text: 'PDF tất cả phường (.zip)'}) : null,
      !S.tai.zip && r.pdf.length === 1 ? el('button', {class: 'btn ghost ts-44', type: 'button', onclick: () => taiVe({ten: r.pdf[0].ten, buf: r.pdf[0].buf, kieu: 'application/pdf'}), text: 'PDF danh mục'}) : null,
      S.tai.bcx ? el('button', {class: 'btn ghost ts-44', type: 'button', onclick: () => taiVe(S.tai.bcx), text: 'Báo cáo kết quả (.xlsx)'}) : null,
      S.tai.bcp ? el('button', {class: 'btn ghost ts-44', type: 'button', onclick: () => taiVe(S.tai.bcp), text: 'Báo cáo kết quả (.pdf)'}) : null),
      el('p', {class: 'hint', id: 'tsDaTai', role: 'status', 'aria-live': 'polite'}),
      el('p', {class: 'hint', text: 'Mở file Excel bằng Microsoft Excel một lần để kiểm tra (file giữ liên kết công thức về sheet phường; Excel có thể hỏi cập nhật liên kết ngoài của file nguồn).'}));
    // theo phường
    K.append(el('h3', {text: 'Theo phường'}));
    const pdfOf = (sh) => r.pdf.find(p => p.sheet === sh);
    const cotPdf = !phuong;
    const tb = el('tbody', {}, r.tonghop.map(t => {
      const p = pdfOf(t.sheet);
      const dc = !t.du ? ['Chưa đủ tủ', 'wait'] : t.khop === true ? ['Khớp', 'ok'] : t.khop === false ? ['Lệch', 'bad'] : ['Không có dòng tổng', 'wait'];
      const gc = t.khop === false ? t.lech.slice(0, 4).map(x => 'cột ' + x.cot + ': tủ ' + fmt(x.tu) + ' / nguồn ' + fmt(x.nguon)).join('; ') : '';
      return el('tr', {class: t.khop === false ? 'lech' : null},
        el('td', {'data-l': 'Phường', class: 'ten'}, t.sheet, gc ? el('span', {class: 'hint', text: gc}) : null),
        el('td', {'data-l': 'Đối chiếu'}, el('span', {class: 'pill ' + dc[1], text: dc[0]})),
        el('td', {'data-l': 'Tủ', class: 'n', text: fmt(t.so_tu, 0)}),
        el('td', {'data-l': 'Chiều dài (m)', class: 'n', text: fmt(t.tot[0])}),
        el('td', {'data-l': 'Đèn', class: 'n', text: fmt(t.tot[2], 0)}),
        el('td', {'data-l': 'Trụ', class: 'n', text: fmt(t.tot[3], 0)}),
        el('td', {'data-l': 'Thiếu năm', class: 'n', text: fmt(t.thieu_nam, 0)}),
        !cotPdf ? el('td', {'data-l': 'Sheet', text: t.bieu || ''}) : el('td', {'data-l': 'PDF'}, p ? el('button', {class: 'btn ghost small ts-44 ts-pdf', type: 'button', 'aria-label': 'Tải PDF phường ' + t.sheet,
          onclick: () => taiVe({ten: p.ten, buf: p.buf, kieu: 'application/pdf'}), text: 'PDF'}) : el('span', {class: 'hint', text: '—'})));
    }));
    K.append(el('div', {class: 'ts-tbl'}, el('table', {}, el('thead', {}, el('tr', {}, ['Phường', 'Đối chiếu', 'Tủ', 'Chiều dài (m)', 'Đèn', 'Trụ', 'Thiếu năm', cotPdf ? 'PDF' : 'Sheet kết quả'].map((h, i) => el('th', {class: i >= 2 && i <= 6 ? 'n' : null, text: h})))), tb)));
    // tồn tại
    const nhom = {};
    r.checks.forEach(c => (nhom[c.loai] = nhom[c.loai] || []).push(c));
    const tt = el('div', {class: 'ts-tt'});
    if (!r.checks.length) tt.append(el('p', {class: 'hint', text: 'Không có tồn tại trong số liệu nguồn.'}));
    Object.entries(nhom).sort((a, b) => b[1].length - a[1].length).forEach(([loai, ds]) => {
      tt.append(el('details', {open: Object.keys(nhom).length <= 3},
        el('summary', {}, el('b', {text: loai}), ' — ' + ds.length + ' mục'),
        el('p', {class: 'hint', text: ds[0].huong}),
        el('ul', {class: 'files'}, ds.slice(0, 200).map(c => el('li', {}, el('span', {}, el('b', {text: c.title || c.sheet || c.ten || ''}), ' ', c.nd, c.dong ? el('span', {class: 'hint', text: ' · ' + c.dong}) : null))))));
    });
    K.append(el('h3', {text: 'Tồn tại trong số liệu nguồn (' + r.checks.length + ')'}), tt,
      el('p', {class: 'hint', text: 'Biểu luôn lập theo đúng số liệu nguồn, không tự sửa số; chi tiết tồn tại có trong sheet "Tồn tại" của Báo cáo kết quả.'}));
  }

  // ---------- khởi động ----------
  async function batDau() {
    try { S.mauK.tu = await HC.IDB.get('dmts_mau'); S.mauK.phuong = await HC.IDB.get('dmts_mau_phuong'); } catch (e) {}
    if (!S.mauK.tu && S.mauK.phuong) S.kieu = 'phuong';
    S.mau = S.mauK[S.kieu];
    ve();
  }
  batDau();
})();
