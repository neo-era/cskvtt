<!-- {% raw %} (GitHub Pages/Jekyll: tai lieu co {{ }} — khong xu ly Liquid) -->
# Hồ sơ hoàn công CÔNG TRÌNH — thiết kế (v3.0, 12/2026)

Tab mới **"Công trình"** trong app Hoàn công CSKVTT: lập trọn bộ hồ sơ hoàn thành công trình xây dựng chiếu sáng (thay đèn LED, cải tạo, xây mới) **không cần file mẫu** — mọi biểu mẫu dựng từ **khối** định nghĩa sẵn, theo quy định hiện hành.

## 0. Yêu cầu anh Lâm (12/12/2026) và các lựa chọn đã chốt
- Loại hồ sơ: **công trình xây dựng** (không phải duy tu QLVH hằng tháng — tab Hồ sơ hiện tại giữ nguyên).
- Đầu ra: **Excel + PDF** (mỗi biểu mẫu 1 sheet, sửa tay được; PDF in sẵn bằng bộ xuất PDF đang có `xuat_pdf.py`).
- Khối lượng: **cả hai** — nhập từ file dự toán/bảng giá hợp đồng (Excel) rồi sửa/bổ sung tay (dán từ Excel được).
- Thứ tự làm việc trên app: **Danh mục trước → Trang nhập thông tin → Khối lượng & đợt nghiệm thu → Tạo hồ sơ**.

## 1. Căn cứ pháp lý hiện hành (tra 12/12/2026 — xem mục 9 điểm còn phải đối chiếu bản gốc)
| Văn bản | Hiệu lực | Dùng cho |
|---|---|---|
| Luật Xây dựng 135/2025/QH15 | 01/7/2026 | Căn cứ chung; Điều 57.4 (thông báo) |
| **NĐ 207/2026/NĐ-CP** (thay NĐ 06/2021) | 01/7/2026 | Điều 15 (nhật ký, bản vẽ hoàn công), 22–24 (nghiệm thu), 28 (hồ sơ hoàn thành); PL IIa, IIb, IVb, VI, VII, X |
| NĐ 217/2026/NĐ-CP (thay NĐ 175/2024; dẫn **VBHN 91/VBHN-BXD** 9/2026) | 01/7/2026 | Phân loại công trình; PL IV (công trình ảnh hưởng lớn an toàn, lợi ích cộng đồng) |
| TT 32/2026/TT-BXD, TT 34/2026/TT-BXD | 01/7/2026 | Thí nghiệm/kiểm định; cấp công trình |
| QĐ 109/2026/QĐ-UBND TP.HCM | 10/12/2026 | Phân cấp quản lý chiếu sáng (Sở XD / UBND xã) — ảnh hưởng tên chủ đầu tư/đơn vị tiếp nhận |
| TCVN 5639:1991 (khi hợp đồng viện dẫn) | — | Nghiệm thu lắp đặt tĩnh, chạy thử thiết bị |

Nguồn toàn văn dùng để dựng: qlda.gxd.vn (NĐ 207 toàn văn) — **đối chiếu congbao.chinhphu.vn trước khi phát hành**; kiểm NĐ 207 đã có văn bản hợp nhất chưa.
Điểm then chốt: **NĐ 207 không ban hành mẫu biên bản nghiệm thu** — chỉ quy định **nội dung bắt buộc** (Điều 22, 23, 24). Vì vậy biểu mẫu biên bản được dựng từ khối sao cho **đủ mọi nội dung bắt buộc**, có bảng đối chiếu "khối ↔ khoản luật" để kiểm. Mẫu có phụ lục chính thức (PL IIb dấu bản vẽ hoàn công, PL VI, PL VII, PL X, PL IVb) dựng **đúng nguyên văn** phụ lục.

## 2. Danh mục hồ sơ (bước đầu tiên trên app)
Danh mục chuẩn = **Phụ lục VII NĐ 207** (31 mục: I. Chuẩn bị đầu tư & hợp đồng 10; II. Khảo sát, thiết kế 5; III. Quản lý thi công 16) — sheet riêng; **Phụ lục X** (11 mục hồ sơ bàn giao đơn vị quản lý, sử dụng) — sheet riêng.
Mỗi mục có cột **bản gốc / bản sao / bản điện tử** (Điều 28) và trạng thái: **App lập** (biểu mẫu do app tạo) / **Đính kèm** (văn bản có sẵn — nhập số, ngày, cơ quan ban hành, số trang) / **Không áp dụng** (lý do, vd "không thuộc diện kiểm tra công tác nghiệm thu theo Điều 25.1 NĐ 207: không có trong PL IX NĐ 207 và PL IV NĐ 217") — diện kiểm tra xét theo **danh mục**, không theo cấp công trình. Danh mục xuất thành sheet "Danh mục hồ sơ" có số thứ tự, số/ngày văn bản, số trang, ghi chú — và quyết định những biểu mẫu nào được tạo.

## 3. Biểu mẫu app lập (v1)
| # | Biểu mẫu | Căn cứ | Ghi chú |
|---|---|---|---|
| 1 | Bìa hồ sơ hoàn thành công trình | — | Tên công trình, địa điểm, chủ đầu tư, nhà thầu, năm |
| 2 | Danh mục hồ sơ hoàn thành công trình | PL VII | Theo mục 2 |
| 3 | Văn bản đề nghị nghiệm thu công việc xây dựng (mỗi đợt) | Điều 22.3 | Mẫu tham khảo |
| 4a | Biên bản nghiệm thu vật liệu, sản phẩm, thiết bị đầu vào (đèn LED, trụ, cáp, tủ…) | Điều 14.6 | Đủ: tên, chủng loại, khối lượng, số sê-ri từng lô; thời gian, địa điểm, thành phần; kết luận; chữ ký, chức vụ; phụ lục. Gắn PL VII III.4, III.8 |
| 4 | Biên bản nghiệm thu công việc xây dựng (mỗi đợt) | Điều 22 | Đủ: tên công việc; thời gian, địa điểm; thành phần; căn cứ; kết luận; chữ ký; phụ lục khối lượng |
| 5 | Biên bản nghiệm thu giai đoạn / bộ phận (tuỳ chọn) | Điều 23 | |
| 6 | Biên bản nghiệm thu lắp đặt tĩnh, chạy thử thiết bị (tuỳ chọn) | Điều 15.10; TCVN 5639 | Tủ điều khiển, đèn |
| 7 | Bảng tổng hợp khối lượng hoàn thành | — | Thiết kế / thực tế / chênh lệch |
| 8 | Danh mục thay đổi thiết kế | PL VII III.1 | Dòng có khối lượng thực tế ≠ thiết kế được gợi ý sẵn |
| 9 | Biên bản nghiệm thu hoàn thành hạng mục/công trình đưa vào sử dụng | Điều 24 | 9 khối khớp đúng điểm a–i Điều 24.5 (gồm đánh giá **điều kiện nghiệm thu**, PCCC, bảo hành mặc định theo Điều 32.5, chữ ký + **dấu pháp nhân**); người ký Điều 24.6: chủ đầu tư, giám sát, thi công chính (🔒), **thiết kế** (mặc định bật, tắt phải ghi lý do); phụ lục tồn tại khi nghiệm thu có điều kiện |
| 10 | Phụ lục tồn tại cần sửa chữa | PL VII III.12 | |
| 11 | Báo cáo hoàn thành công tác giám sát (tuỳ chọn, khi đơn vị lập là TVGS) | PL IVb | 13 nội dung |
| 12 | Báo cáo hoàn thành thi công gửi cơ quan chuyên môn (chỉ khi thuộc diện kiểm tra) | PL VI | |
| 13 | Khung tên/dấu bản vẽ hoàn công (in dán hoặc đóng lên bản vẽ PDF) | PL IIb Mẫu dấu 1, 2 | |
| 14 | Biên bản bàn giao hồ sơ cho đơn vị quản lý, sử dụng | PL X | |
**Mọi mẫu không có trong phụ lục NĐ 207 ghi "Mẫu tham khảo" ở chân trang — không bao giờ ghi "Mẫu số … NĐ 207".** Mẫu theo phụ lục ghi đúng "Phụ lục … NĐ 207/2026/NĐ-CP".
Nhật ký thi công: dùng tab **Nhật ký** đã có (điền nhật ký hệ thống) — v1 không dựng lại.

## 4. Kiến trúc "khối"
- Mỗi biểu mẫu = **danh sách khối** trong `src/ct_mau.json` (có JSON Schema `ct_mau.schema.json`; Python và JS cùng đọc). Mỗi khối: `id` cố định, `loai`, `khoa` (🔒), `khoan_luat: ["Đ24.5.d", …]`; mẫu có `id@version`. Khối chuẩn: `quoc_hieu` (tên đơn vị + Quốc hiệu, tiêu ngữ, số hiệu, địa danh ngày tháng), `tieu_de`, `thong_tin` (bảng nhãn: giá trị), `can_cu` (danh sách căn cứ), `thanh_phan` (các bên + người + chức vụ), `doi_tuong`, `bang` (bảng khối lượng/hạng mục có cột cấu hình, tự ngắt trang, lặp tiêu đề), `danh_gia` (các câu đánh giá có ô chọn Đạt/Không đạt), `ket_luan`, `doan` (đoạn văn tự do), `chu_ky` (2–4 cột ký, chức danh, họ tên, có/không dấu), `phu_luc`.
- Chữ trong khối dùng **trường** dạng đường dẫn `{cong_trinh.ten}`, `{ben.chu_dau_tu.dai_dien}`, `{dot.ngay}` với bộ lọc `|ngay_dai` ("ngày 12 tháng 12 năm 2026"), `|tien` (1.234.567), `|so_vn`, `|bang_chu`; `{{` = dấu `{` thật. Bộ thay trường và **dò trường thiếu** chỉ có ở Python (`ct_truong.py`), giao diện gọi qua worker. Trường trống → dòng chấm "……" và **báo thiếu** trước khi tạo (tên trường, biểu mẫu dùng nó).
- Chữ người dùng luôn ghi dạng **chuỗi** (chữ bắt đầu "=" không thành công thức). Công thức do bộ dựng sinh chỉ dùng hàm `TinhCongThuc` tính được (SUM/MIN/MAX/ROUND/IF) — test chặn hàm khác. Mọi ký tự trong mẫu (vd ☐ ☒ ✓) phải có trong font Liberation Serif — test kiểm cmap.
- Bộ dựng `src/ct_dung.py`: khối → sheet openpyxl (A4 dọc, lề, **một vùng in/sheet**, lặp dòng tiêu đề, chân trang "Trang x / y", font Times New Roman 13/12) → Excel; **tự đặt chiều cao dòng** bằng mô hình đo chữ `do_rong_chu` (để in thẳng từ Excel không cắt chữ); không để ô gộp vắt qua chỗ chia trang; PDF qua `xuat_pdf.xuat`. Tên sheet ≤ 31 ký tự, không trùng, bỏ `[]:*?/\` (vd `04-BBNT-D03`).
- **Tùy biến biểu mẫu** (đúng ý "form tạo theo các khối"): mở biểu mẫu → danh sách khối → ẩn/hiện, đổi thứ tự, sửa chữ khối văn bản, thêm khối `doan`. Mẫu riêng lưu **dạng phần chỉnh trên mẫu gốc** (`base: id@version` + ẩn/thứ tự/sửa chữ) để mẫu gốc cập nhật theo luật vẫn áp được; khối không còn ở mẫu gốc → báo. Khối 🔒: không xoá/ẩn, không sửa thành rỗng, giữ **thứ tự tối thiểu** căn cứ → thành phần → nội dung → kết luận → chữ ký — kiểm lại trên **file xuất**, không chỉ trên giao diện. JSON mẫu nhập từ người khác: kiểm schema, giới hạn 1 MB.
- Dữ liệu công trình: IndexedDB store `ct_congtrinh`, `ct_mau` (nâng DB lên v2, xử lý `onversionchange`), `navigator.storage.persist()`; nhiều công trình; **Xuất/Nhập JSON** (`schema_version` + dãy hàm nâng cấp v1→v2…, có test file mẫu từng bản cũ). Mỗi dòng khối lượng có **mã ổn định (uuid)**, đợt nghiệm thu trỏ theo mã → nhập lại dự toán không làm hỏng đợt. Các bên chọn từ danh bạ được **sao chép vào công trình** (sửa danh bạ không đổi hồ sơ đã lập). Thành phần ký, số hiệu, ngày ghi **riêng từng đợt**. Hai tab cùng mở: số `rev` + `BroadcastChannel` → báo xung đột, không âm thầm ghi đè. Không gửi dữ liệu lên GitHub (repo công khai); test dùng dữ liệu thật đặt ngoài repo.
- Mã giao diện tab mới tách `ct.js`/`ct.css` (nạp khi mở tab, `?v=BUILD`), thêm vào SHELL của `sw.js`. Đang tạo hồ sơ → khoá nút gửi việc ở các tab khác (worker dùng chung).

## 5. Trang nhập thông tin
Nhóm: **Công trình** (tên, địa điểm — phường mới theo NQ 1685/2025, loại & cấp công trình, nguồn vốn, QĐ phê duyệt BCKTKT số/ngày, giá trị) · **Hợp đồng** (số, ngày, giá trị, thời gian thực hiện, bảo hành) · **Các bên** (chủ đầu tư/ban QLDA, tư vấn giám sát, nhà thầu thi công, tư vấn thiết kế, đơn vị quản lý sử dụng — tên, đại diện, chức vụ, người ký nghiệm thu) · **Tiến độ** (ngày khởi công, hoàn thành, nghiệm thu hoàn thành) · **Căn cứ** (danh sách văn bản, gợi ý sẵn theo mục 1, sửa được).
Hỗ trợ nhập nhanh: lưu "hồ sơ các bên" để chọn lại cho công trình sau (tên công ty, người đại diện).

## 6. Khối lượng & đợt nghiệm thu
- Nhập Excel dự toán/bảng giá (.xlsx, .xlsm; **.xls** qua xlrd thêm vào pylibs): chọn sheet; tự nhận cột STT / Mã hiệu / Nội dung / Đơn vị / Khối lượng (tiêu đề 1–2 dòng, ô gộp lấy giá trị ô trên-trái, bỏ dòng/cột ẩn; cho chọn lại cột nếu đoán sai), giữ cấp mục (I, II, 1, 1.1). Đọc 2 lần (thường + `data_only`); ô công thức không có giá trị lưu sẵn → tính bằng `TinhCongThuc`, không tính được → báo đúng ô.
- Bảng sửa được: thêm/xoá dòng, dán từ Excel, cột **KL thiết kế / KL thực tế** (mặc định = thiết kế).
- **Đợt nghiệm thu**: ngày, tên công việc, chọn dòng khối lượng thuộc đợt, đánh dấu **công việc khuất lấp** (mương cáp, ống bảo vệ, móng trụ, cọc tiếp địa — ghi "nghiệm thu trước khi lấp") → sinh cặp Văn bản đề nghị + Biên bản nghiệm thu công việc mỗi đợt; Σ KL các đợt so KL thực tế với sai số 0,001 (báo dòng thiếu/thừa). Ngày nghiệm thu trước ngày khởi công hoặc sau ngày nghiệm thu hoàn thành → **chặn tạo**, báo đợt.

## 7. Tiêu chí đạt (đo được)
1. Danh mục: **31 mục PL VII và 11 mục PL X, hai sheet riêng**, đúng nhóm/thứ tự/lời văn nguyên văn; mỗi mục có trạng thái + bản gốc/sao; sheet khớp lựa chọn.
2. Mỗi biên bản Điều 14.6/22/24 **đủ 100% nội dung bắt buộc**: danh sách kiểm lập từ **nguyên văn** điều luật (từ điển `k22`/`k24`/Đ14.6 trong `tests/test_ct.py`, mỗi khoản 1 câu kiểm), test **đọc chữ trên file Excel/PDF đã xuất** (không đọc JSON mẫu); test đột biến xoá 1 khối 🔒 → test phải báo lỗi.
3. Không còn trường `{…}` chưa thay trong file xuất; trường thiếu được liệt kê trước khi tạo (tên trường, biểu mẫu dùng nó).
4. Excel mở được (openpyxl + LibreOffice), 0 lỗi công thức; PDF: tiếng Việt đủ dấu, A4, chân trang "Trang x / y", không ô bị cắt chữ.
5. Nhập dự toán: nhận đúng cột trên ≥ 2 file dự toán thật (G8/Dự toán GXD dạng thường gặp); tổng khối lượng giữ nguyên.
6. Đợt nghiệm thu: Σ KL các đợt = KL thực tế, lệch → cảnh báo dòng.
7. Tùy biến mẫu: ẩn/đổi thứ tự/sửa chữ → file xuất đổi theo; khối 🔒 không xoá được; mẫu riêng xuất/nhập JSON vòng tròn không mất.
8. Lưu/khôi phục công trình sau khi đóng app; xuất/nhập JSON; JSON hỏng → báo lỗi, không sập.
9. Giao diện: theo phương án UI được chọn (ghi tên sau chốt UI); light/dark; mobile 360px dọc + 844×390 ngang không tràn; bàn phím; PWA offline (tab mới có trong SHELL, mất mạng sau lần đầu vẫn mở được).
10. Hiệu năng: công trình 500 dòng khối lượng, 10 đợt (~60 trang) → tạo Excel + PDF < 30 giây trên Chrome laptop văn phòng (Playwright Chromium trong máy kiểm thử), **sau khi bộ xử lý đã sẵn sàng** (không tính nạp Pyodide).
11. Chân trang: mẫu tham khảo ghi "Mẫu tham khảo"; không mẫu nào ghi "Mẫu số … NĐ 207" sai.

Ca xấu: file dự toán không có dòng tiêu đề / cột gộp / khối lượng là công thức; số kiểu VN "1.234,5"; công trình không có đợt nào; người ký trống; tên rất dài; ngày nghiệm thu trước ngày khởi công (cảnh báo); 2 tab mở cùng lúc.

## 8. Lộ trình
- **v3.0 (đợt này)**: mục 2–7, biểu mẫu 1–4, 4a, 7–10, 13, 14 + tuỳ biến khối.
- Gợi ý thêm từ chuyên gia (thực tế TP.HCM) xếp vào v3.1: biên bản kiểm tra hiện trường / bàn giao mặt bằng (có ảnh); biên bản đo điện trở tiếp địa, cách điện cáp (trị số đo / cho phép, thiết bị đo, hạn kiểm định); biên bản đóng điện, vận hành thử, đo độ rọi/độ chói; phụ lục ảnh nghiệm thu từng đợt; bảng xác định khối lượng hoàn thành để thanh toán (theo NĐ hợp đồng 2026 — phải tra trước).
- v3.1: biểu mẫu 5, 6, 11, 12; đóng dấu PL IIb lên bản vẽ PDF; nối khối lượng từ nhật ký.
- v3.2: dựng nhật ký thi công PL IIa từ đợt nghiệm thu (khi không có nhật ký hệ thống).

## 9. Rủi ro / còn phải xác minh
- Chưa có nguyên văn PL IIa, IIb, VI, VII, X NĐ 207 (đang lấy từ công báo) — dựng mẫu theo nguyên văn, không theo bài tóm tắt.
- Công trình chiếu sáng cấp III/IV có thuộc diện kiểm tra công tác nghiệm thu không (PL IV NĐ 217) — chưa đối chiếu bản gốc → app cho chọn, mặc định "không thuộc diện", ghi rõ căn cứ.
- Mẫu nội bộ Trung tâm QLGT&HTKT / Sở XD (nếu có) có thể khác — cho phép chỉnh khối để khớp.

## 10. Giao diện đã chốt (chuyên gia UX, 12/12/2026)
**Khung B "Bàn làm việc 2 cột"** + từ A: số thứ tự 1–4 trên mục cột trái, nút "Tiếp ›", nút chọn 3 trạng thái ở danh mục + từ C: bộ chỉnh khối kèm xem trước A4 (chỉ trong mục "Biểu mẫu & khối").
Bắt buộc: mobile dọc thay thanh mục bằng nút "Mục 2/6: Thông tin ▾"; tab chính tự cuộn tới tab đang mở; mỗi bên 1 cột ở 360px · ngang 844×390: đầu trang cuộn đi, thanh mục + nút gộp ≤56px, nội dung ≥220px · mọi nút ≥44px · tương phản: nút chữ tối trên nền vàng (hoặc nền #8f5a00), A4 xem trước nền trắng cả khi tối · mục cột trái là `<button aria-current>`, 3 trạng thái `role=radiogroup` + phím mũi tên, `:focus-visible`, ô thiếu `aria-invalid` + `aria-describedby` · chỉnh khối không cần kéo: ↑ ↓ 👁 ✎ (sửa chữ mở bảng từ dưới), kéo thả chỉ là thêm trên máy tính; khối 🔒 tắt nút ẩn và nút dời sai thứ tự tối thiểu, có lý do; mobile xem trước toàn màn hình · cảnh báo thiếu ở 3 nơi (tại ô bằng chữ "Thiếu · dùng ở …", số ở cột trái, danh sách ở bước Tạo — bấm nhảy tới ô; ngày nghiệm thu ngoài khoảng → chặn Tạo) · danh mục ghi số kèm nhóm ("III.6"), lọc theo trạng thái, chọn "Không" bắt buộc lý do.
NÊN (nhận): "Đã lưu hh:mm", báo xung đột 2 tab; ô ngày `type=date`, số `inputmode=decimal`; bảng khối lượng tiêu đề dính, mobile dạng thẻ, thanh Σ đợt/KL; bấm khối → xem trước cuộn tới; nút "Áp mặc định chiếu sáng"; tiến độ ghi % bằng chữ.

## Nhật ký duyệt
- 12/12/2026 — Chốt UI: chuyên gia UX chọn B + phần A, C như mục 10.
- 12/12/2026 — Chốt 1 (tiêu chí): chuyên gia nghiệp vụ xây dựng **DUYỆT CÓ ĐIỀU KIỆN** (6 bắt buộc: thêm BB nghiệm thu vật liệu/thiết bị đầu vào Điều 14.6; người ký Điều 24.6 gồm thiết kế, ≤5 cột; BB hoàn thành đủ điểm a–i; đổi tên "Văn bản đề nghị nghiệm thu", ghi "Mẫu tham khảo"; diện kiểm tra dẫn Điều 25.1 a+b, không theo cấp; tiêu chí 1 rõ 31 + 11, dẫn VBHN) — **đã áp**. Chuyên gia kỹ thuật **DUYỆT CÓ ĐIỀU KIỆN** (9 bắt buộc: mẫu JSON + schema dùng chung; danh sách kiểm từ nguyên văn, test trên file xuất + đột biến; cú pháp trường + bộ lọc; ép chuỗi, giới hạn hàm; chiều cao dòng; schema dữ liệu có version/uuid/sao chép bên ký; mẫu riêng dạng phần chỉnh; nhập .xls/công thức/ô gộp/chọn sheet; dữ liệu thật ngoài repo) — **đã áp**; góp ý NÊN (tách ct.js, kiểm font, tên sheet, persist, BroadcastChannel, IDB v2, tiêu chí đo được, khoá worker) — **nhận hết**.
- **12/12/2026 — Chốt 2 — chuyên gia nghiệp vụ QLCL công trình:** DUYỆT CÓ ĐIỀU KIỆN. Đã áp 10 điểm bắt buộc:
  - ngày, số văn bản riêng từng đợt/lô;
  - văn bản đề nghị nghiệm thu có số riêng, kính gửi chủ đầu tư, có "Nơi nhận";
  - trích yếu NĐ 207 đúng, bỏ lặp "Quyết định số";
  - căn cứ BB nghiệm thu công việc thêm văn bản đề nghị, BB nghiệm thu vật liệu, nhật ký thi công; thêm nhà thầu phụ (Đ22.5.c); ô người ký trống thì chặn tạo hồ sơ;
  - BB hoàn thành: tách 4 điều kiện Đ24.1 a–d, câu PCCC phải ghi căn cứ, có tồn tại thì bắt buộc ghi "nghiệm thu có điều kiện" + phạm vi sử dụng + thời hạn khắc phục, đối tượng nghiệm thu ghi rõ quy mô, đoạn thêm không được đặt sau chữ ký;
  - bảng khối lượng nới cột (hết "###"), thêm chủ đầu tư ký;
  - III.1/III.12 danh sách rỗng thì tự ghi "Không áp dụng";
  - thêm biểu Danh mục bản vẽ hoàn công; khung tên dùng Mẫu dấu 2 khi có nhà thầu phụ;
  - PL X mặc định bản sao, danh mục PL VII thêm cột "Bản điện tử";
  - thống nhất lý do III.14/X.10; I.7 bắt buộc ghi điều khoản miễn giấy phép.

  Nhận các góp ý NÊN: III.10 mặc định đính kèm; cảnh báo mục đính kèm chưa ghi số/ngày; bìa ghi gói thầu và hợp đồng; tách bảo hành thiết bị. Chưa làm: thêm đơn vị quản lý vận hành vào thành phần BB Đ24 (QĐ 109/2026 chưa xác minh).
- **12/12/2026 — Chốt 2 — chuyên gia QA (vòng 1):** KHÔNG DUYỆT (B1–B9). Đã sửa:
  - **B1 hiệu năng:** 500 dòng × 10 đợt từ 71 s xuống 5,6 s trên trình duyệt. Cách làm:
    - gộp ô không kiểm trùng;
    - dùng lại kiểu ô;
    - định dạng in trên Workbook trong bộ nhớ;
    - kiểm tra và dựng file chỉ một lần;
    - PDF vẽ thẳng từ Workbook.
  - **B2:** khoá worker chéo giữa các tab (`ctBusy`, `HC.ban`).
  - **B3:** gộp `ct_ds` từ IndexedDB khi lưu; công trình đã xoá không sống lại; báo xung đột khi 2 tab ghi cùng lúc (`ghi_boi`).
  - **B4:** dòng thêm tay được giữ khi nhập lại dự toán; dòng sẽ mất phải hỏi trước.
  - **B5:** chọn cột dự toán theo độ rộng thật, tối đa 60 cột.
  - **B6:** "+ Đoạn văn" chỉ thêm vào mẫu riêng khi bấm Lưu.
  - **B7:** khối 🔒 phải giữ phần nhãn theo luật; kiểm cả ở giao diện lẫn lõi.
  - **B8:** không còn trang chỉ có tiêu đề bảng lặp + khối ký (kéo theo ≥2 dòng cuối bảng).
  - **B9:** chống tràn ngang; vùng chạm ≥44px.

  Test: `test_ct` 77/77, Playwright 29/29, kịch bản QA `qa1`/`qa2` hết LỖI.
- **12/12/2026 — Chốt 2 — chuyên gia QA (vòng 2):** DUYỆT CÓ ĐIỀU KIỆN. Kiểm lại B1–B9 đều đạt.
  - Kịch bản QA: qa1 23/23, qa2 14/14 (bộ lớn hết 5,7 s), qa4 4/4 (mất mạng vẫn tạo được hồ sơ).
  - Điều kiện còn lại trước khi phát hành chính thức:
    - **C1:** đối chiếu lời văn PL VII / PL X với bản công báo, đổi cờ `nguyen_van` thành true;
    - **C2:** đã sửa câu chữ tiêu chí 2 cho khớp cách kiểm trong `test_ct.py`;
    - **C3:** thử nhập ≥ 2 file dự toán G8/GXD thật.
  - Đã áp góp ý NÊN: tên bộ nhớ đệm vỏ ứng dụng (`sw.js`) đổi theo từng bản dựng.
- **12/12/2026 — C1 đối chiếu bản NĐ 207/2026 có chữ ký (anh Lâm gửi):**
  - **Phụ lục VII, Phụ lục X** (trang 91–93, 97): 42/42 mục khớp nguyên văn. Sửa tên nhóm III thành "HỒ SƠ QUẢN LÝ THI CÔNG XÂY DỰNG CÔNG TRÌNH" (bản cũ ghi thừa "CHẤT LƯỢNG"). III.14 khớp. Đổi cờ `nguyen_van` thành true.
  - **Đ14.6:** thêm khối "Các yêu cầu khác"; tiêu đề khối thành phần đổi thành "Thành phần ký biên bản nghiệm thu".
  - **Đ22:** khớp. Thêm cảnh báo khi nghiệm thu muộn hơn 24 giờ sau ngày đề nghị (khoản 3).
  - **Đ24:** khoản 1 a–d, khoản 5, khoản 6 khớp. Điểm d bổ sung "hạng mục công trình, ". Khoản 3: giới hạn phạm vi sử dụng chỉ ghi "nếu có" (chuyển từ lỗi sang cảnh báo).
  - **Đ32.5:** bảo hành tối thiểu 12 tháng (24 tháng với cấp đặc biệt/cấp I) → thêm cảnh báo.
  - **PL IIb Mẫu số 1, Mẫu số 2:** khớp.
  - Test: `test_ct` 79/79, Playwright 29/29.
<!-- {% endraw %} -->
