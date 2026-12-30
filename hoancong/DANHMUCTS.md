<!-- {% raw %} -->
# Tab "Tài sản theo tủ" — Danh mục tài sản chiếu sáng theo từng tủ (v3.1.0)

Tích hợp skill `danh-muc-tai-san-chieu-sang-theo-tu` (v1.0, quy tắc chốt với anh Lâm 17/12/2026) vào app Hoàn công CSKVTT. Mọi xử lý chạy trong trình duyệt (Pyodide, worker dùng chung); file mẫu và file nguồn không gửi đi đâu, không đưa lên repo (repo công khai).

## 1. Đầu vào → đầu ra
- **Vào:**
  - File mẫu `.xlsx`: sheet `Danh muc tai san` (dòng 8–9 tiêu đề, 10 thông tin tủ, 11–50 mục 1–6, 51 TỔNG CỘNG) và `Bảng giá ước tính` (đơn giá D, ghi chú E).
  - File nguồn **Tách khối lượng phường/xã (CSTT)**: mỗi phường một sheet đang hiện, tên `NN.Tên phường`.
  - Tuỳ chọn: tên bộ hồ sơ (hậu tố tên file); phạm vi (tất cả / một phường / thử N tủ đầu); có hoặc không điền Nguyên giá.
- **Ra (tải về):**
  - `Danh mục tài sản theo tủ - <tên>.xlsx`: bản sao file nguồn + mỗi tủ một sheet `PP-NN.<tên tủ>` + `Bảng giá ước tính`.
  - PDF theo phường (mỗi phường một file, tải gộp `.zip`).
  - `Báo cáo kết quả thực hiện - … .xlsx` + `.pdf` (Tổng hợp theo phường, Danh sách tủ, Tồn tại).
  - Bảng đối chiếu tiêu chí ĐẠT/KHÔNG và danh sách tồn tại hiện ngay trên màn hình.

## 2. Quy tắc điền
Giữ nguyên bảng quy tắc trong SKILL.md: dòng 10, cột (5), dòng nhóm, cột (9)/(12) giá, cột (10) trống, ô vàng. Các bẫy dữ liệu cũng giữ nguyên: dòng `pe` là dòng tổng, tủ chỉ ghi `PE`, 4 kiểu ngày, ô chuỗi rỗng `N()`, dòng 6 SUBTOTAL, không mở–lưu file nguồn bằng openpyxl, định dạng số `[$-42A]`.

## 3. Tiêu chí đạt (đo được)
1. Đủ tủ, mỗi tủ một biểu, kể cả tủ chỉ ghi `PE`; không lấy dòng tổng `pe`. Test: số biểu bằng số dòng tủ đếm độc lập.
2. Tổng chiều dài, trạm, đèn, trụ, cần, cáp theo tủ khớp dòng `pe` của từng phường (sai số < 0,51). Lệch thì báo KHÔNG, ghi rõ phường.
3. File nguồn không bị đụng: chỉ 4 phần khung thay đổi (`[Content_Types].xml`, `workbook.xml.rels`, `workbook.xml`, `styles.xml`). Link ngoài, tên vùng, ghi chú giữ nguyên byte.
4. Giữ link công thức: LibreOffice tính lại file xuất ra kết quả trùng giá trị ghi sẵn. Kiểm trong bộ test (trình duyệt không có LibreOffice).
5. Năm chỉ lấy NĂM; ô thiếu năm để trống, giữ màu vàng và có trong sheet Tồn tại.
6. PDF: mỗi phường một file, đủ biểu, lặp 2 dòng tiêu đề bảng ở mọi trang, không ô lỗi (#REF, #N/A…), lý trình nhiều đoạn không bị cắt chữ.
7. Báo cáo kết quả thực hiện có đủ 3 sheet, xuất được xlsx + pdf.
8. Kết quả trong trình duyệt **trùng byte nội dung sheet** với bản chạy skill bằng Python thường trên cùng dữ liệu (đối chiếu 2 đường chạy).
9. Bố cục mẫu hoặc tiêu đề cột nguồn khác bố cục đã biết → dừng, báo rõ ô nào sai; không sinh file sai.
10. Hiệu năng: 7 phường / khoảng 400 tủ tạo xong Excel + PDF dưới 3 phút trên máy văn phòng; có thanh tiến độ theo phường/tủ; không treo giao diện.
11. Giao diện (chuẩn app): sáng/tối, 360/390/ngang 844×390 không tràn, vùng chạm ≥ 44 px, bàn phím, nhớ file mẫu (IndexedDB) như tab Hồ sơ; dùng được khi offline sau lần tải đầu.
12. Ca xấu: file không phải xlsx, file hỏng, nguồn không có sheet phường, mẫu thiếu sheet, tủ trùng tên (tên sheet trùng → thêm số), tên tủ có ký tự cấm, 0 tủ → báo rõ, không sập.

## 4. Kiến trúc
- `src/dmts.py`: chuyển 3 script của skill (build, inject, report) thành hàm thuần nhận và trả bytes. Không dùng `lxml` (Pyodide của app không có): sheet dựng bởi openpyxl đọc bằng `xml.etree`; khung workbook/styles của file nguồn sửa **mức chuỗi** (chèn phần tử, cập nhật `count`) để không làm mất khai báo namespace (`mc:Ignorable`).
- PDF: dựng workbook **chỉ giá trị** (từ cache) cho từng phường → `xuat_pdf.xuat` (renderer của app, lặp `print_title_rows` 8:9). Không cần LibreOffice.
- Worker: lệnh `dmts` (giống `ct`), báo tiến độ qua `postMessage`.
- Giao diện: `dmts.js` + CSS dùng lại lớp của app, nạp khi mở tab lần đầu.
- Test: `tests/test_dmts.py <mẫu> <nguồn>` — chạy cả đường skill gốc (subprocess) lẫn `dmts.py`, so khớp, kiểm tiêu chí 1–9, 12, kiểm LibreOffice tính lại. Playwright cho tiêu chí 10–11.

## 5. Nhật ký duyệt
- **17/12/2026 — Chốt UI — chuyên gia UX:** chọn bố cục B (1 cột), ghép hàng số tổng và thứ tự "đối chiếu trước, tải về sau" của A. Đã áp đủ 9 điểm bắt buộc:
  - tab ngắn "Tài sản" trên mobile, tự cuộn tab vào màn hình;
  - ô tên có `type="text"`, lọc ký tự cấm, hiện trước tên file;
  - vùng chạm ≥ 44 px; nút PDF không vỡ chữ;
  - bảng phường thành thẻ trên mobile, dòng Lệch tô đỏ;
  - thứ tự: số tổng → tiêu chí → tải về → theo phường → tồn tại; có cảnh báo khi có tiêu chí KHÔNG;
  - đủ trạng thái trống / đang chạy / lỗi; có tiến độ và nút Dừng;
  - pill có chữ; focus về tiêu đề Kết quả sau khi chạy xong.
- **17/12/2026 — Chốt 1 — chuyên gia nghiệp vụ:** DUYỆT CÓ ĐIỀU KIỆN. Đã áp:
  - **Năm:** tính đúng như công thức Excel (số gõ thẳng, số seri ngày, chuỗi ISO). Công thức năm đổi sang kiểm 4 chữ số bằng `SUMPRODUCT/MID`. LibreOffice tính lại khớp giá trị ghi sẵn.
  - **Cảnh báo mới:**
    - năm bất thường (< 1975 hoặc > năm hiện tại), ngày sai định dạng;
    - số lượng dạng chữ, số âm, số lẻ ở cột đếm;
    - tủ thiếu tên (không lập biểu), dòng không thuộc tủ nào;
    - trùng mã PE giữa các phường;
    - tủ không có đoạn tuyến, thiếu tên tuyến hoặc lý trình;
    - đơn giá trống, sheet phường đang ẩn.
  - **Đối chiếu dòng `pe`:** so đủ 35 cột; cột đếm phải khớp tuyệt đối, cột chiều dài cho lệch < 1 (do dòng tổng làm tròn).
  - **Tồn tại:** ghi dòng nguồn và hướng xử lý.
- **17/12/2026 — Chốt 1 — chuyên gia kỹ thuật:** DUYỆT CÓ ĐIỀU KIỆN. Đã áp:
  - **Khung workbook/styles:** sửa ở mức chuỗi. Dừng khi gặp tiền tố namespace lạ. Khai báo `xmlns:r` trên từng `<sheet>` nếu gốc không khai.
  - **Chịu được dạng khác:** thiếu `definedNames`; Id quan hệ lạ; part mới đặt tên `dmts{n}.xml`.
  - **Tên sheet:** NFC, bỏ ký tự điều khiển, tối đa 31 đơn vị UTF-16; chống trùng không phân biệt hoa/thường, gồm cả sheet sẵn có; kiểm lại tên sau khi đặt.
  - **TC8:** so từng ô (giá trị, công thức, kiểu) với skill gốc.
  - **PDF:** gán `print_title_rows`, dùng giá trị cache; dòng 10 tự đo chiều cao; `xuat_pdf` hỗ trợ "thu nhỏ cho vừa" (`shrinkToFit`).
  - **Worker:** tiến độ qua loại tin riêng `dmtsstage`, khoá chéo giữa các tab.
  - **Offline:** `sw.js` và `build.sh` có thêm `dmts.js` và `dmts.css`.
  - **Bộ nhớ:** đọc file nguồn `read_only`, giải phóng giữa các bước.
- **Đo được:** `test_dmts` 39/39; Playwright 24/24. Trên trình duyệt: 402 tủ / 7 phường, Excel + 7 PDF + báo cáo hết 62 s. Hồi quy: `test_ct` 80/80, Playwright tab Công trình 29/29, `test_bcsc` 60/60; `test_pdf` 25/26, mục lỗi đã có từ trước, không do lần sửa này.
- **17/12/2026 — Chốt 2 — chuyên gia nghiệp vụ:** DUYỆT CÓ ĐIỀU KIỆN. Kiểm cả 402 biểu theo từng ô, đối chiếu với dòng nguồn: 0 lệch. 37 tồn tại đều đúng thực tế.
  - **Bắt buộc, đã sửa:** sheet Tồn tại của báo cáo thêm cột "Dòng nguồn" và "Hướng xử lý". Hướng xử lý ghi riêng cho từng ca: #N/A do file liên kết ngoài, tủ mới chỉ ghi "PE".
  - **NÊN, đã nhận:**
    - ô C10/E10 còn thiếu (chỉ ghi "PE", địa chỉ trống) giữ vàng;
    - lý trình trống ghi "(chưa có lý trình)";
    - số trong câu tồn tại ghi kiểu Việt Nam;
    - trang Tổng hợp ghi tổng số tồn tại và số tủ có tồn tại, kèm số bản quy tắc.
  - **NÊN, chưa làm:** nới cột F của mẫu (nằm trong file mẫu); lỗi nội dung mẫu ("[….]", dấu `"` thừa ở 3.4, độ mạ ≥55 µm khác ≥80 µm) — báo anh Lâm sửa mẫu.
  - test_dmts 42/42.
- **17/12/2026 — Chốt 2 — chuyên gia QA:** DUYỆT CÓ ĐIỀU KIỆN. Kết quả: test_dmts 42/42, Playwright 24/24, kịch bản QA riêng (bàn phím, file sai, chạy 2 lần, dừng, khoá chéo, mobile).
  - **Bắt buộc, đã sửa:** mới tải app một lần thì không mở lại được khi offline, vì `pylibs.zip` chưa được lưu (lỗi vỏ app, ảnh hưởng mọi tab). `sw.js` giờ lưu sẵn `py/pylibs.zip?v=BUILD` ngay khi cài. Chạy `qa6.js`: tải 1 lần → offline → tải lại → sẵn sàng, đạt 2/2 lần.
  - **NÊN, đã nhận:**
    - kiểm file mẫu ngay khi chọn, sai thì không nhớ;
    - khi đã dừng, dòng PDF báo "Không — thiếu PDF N phường";
    - bấm Lập lúc tab khác đang bận thì không xoá kết quả cũ;
    - ghi rõ nút Dừng không cắt ngang được bước lập biểu;
    - báo cáo khi bỏ Nguyên giá ghi "không điền".
  - **Chưa làm:** trang mồ côi của báo cáo PDF; tương phản thanh tiến độ ở giao diện tối.
  - Sau khi sửa: test_dmts 42/42; Playwright 24/24 (402 tủ trong 67 s); Playwright tab Công trình 29/29.

## 6. Kiểu "Mỗi phường 1 sheet" (v3.2.0, 17/12/2026)
- **Yêu cầu anh Lâm:** thêm tùy chọn chạy theo file mẫu chốt "Danh mục tài sản theo tủ - 59 Cầu Kiệu A4 ngang-mẫu chốt": 1 phường = 1 sheet (không phải mỗi tủ 1 sheet), giữ link công thức, không xuất PDF.
- **Mẫu chốt:** 1 sheet; dòng 1–4 tiêu đề (in lặp $3:$4); mỗi tủ 1 khối 44 dòng = dòng "Tên tuyến đường" + 40 dòng tài sản + "TỔNG CỘNG" + 2 dòng trống; cuối sheet "Ghi chú hướng dẫn kê khai" + "NGƯỜI LẬP BIỂU". Cột H số lượng, S đơn giá (nền xanh), T = H×S, T đầu khối = SUM khối. Cột I (năm đầu tư) để trống, J = năm lắp đặt tủ.
- **Kết quả:** chèn vào bản sao file nguồn, mỗi sheet phường nguồn → 1 sheet tên bỏ hậu tố "(…)" (vd "59.Cầu Kiệu(PN)" → "59.Cầu Kiệu"); vùng in A1:T…, lặp tiêu đề $3:$4. Báo cáo kết quả chỉ xlsx.
- **Nhận diện cột nguồn theo tiêu đề** (dùng chung cả 2 kiểu): file Q10/Q11 (B mã PE, C tuyến, D tủ…), file PN có thêm cột "Phường/Xã" (tuyến D, tủ E, năm AP "Năm lắp đặt"), sheet Công viên Gia Định (không có cột Phường/Xã, năm AO); không có cột đèn "Khác" thì dòng 3.6 = 0. Dòng tổng: "pe" cột B, "TỔNG CỘNG" cột A, hoặc dòng cuối không chữ có số. Đoạn con không ghi tên tuyến thì lý trình lấy tên đoạn (giống mẫu chốt, vd "KC_CBT_1: 1 - 5"). Cột "Năm lắp đặt" ghi năm dạng chữ "2013" là hợp lệ.
- **Tiêu chí (đo được):** đối chiếu từng ô A..T với mẫu chốt 59.Cầu Kiệu (49 khối, 2160 dòng) = 0 lệch (lý trình so bỏ khoảng trắng); 159 tủ PN = đếm độc lập; tổng 35 cột khớp dòng tổng 4 phường; LibreOffice tính lại 13.825 ô công thức = giá trị ghi sẵn; chỉ 4 phần khung nguồn đổi; nguồn Q10/Q11 với mẫu chốt: 402 tủ / 7 sheet đạt.
- **Kiểm:** `python3 tests/test_dmts_phuong.py <mẫu chốt> <nguồn PN> [<nguồn Q10/Q11>]` 28/28; test_dmts (kiểu cũ) 42/42; Playwright kiểu phường 20/20, kiểu tủ 21/21.
- **Nhật ký duyệt Chốt 2 (18/12/2026):**
  - Chuyên gia nghiệp vụ: DUYỆT CÓ ĐIỀU KIỆN — dò 159/159 tủ, 0 lệch; sheet 59.Cầu Kiệu trùng mẫu chốt 0 ô lệch. Bắt buộc đã áp: giữ hậu tố phường trong tên sheet ("23.Công viên Gia Định - P.ĐN"); cột Phường của báo cáo ghi tên phường chuẩn ("Đức Nhuận (Công viên Gia Định)"); anh Lâm chọn để Công viên Gia Định sheet riêng. NÊN chưa làm (báo anh): dòng TỔNG CỘNG mỗi khối ra 0 do công thức của mẫu; năm lắp đặt 2025–2026 có thể là năm thay tủ.
  - QA: DUYỆT CÓ ĐIỀU KIỆN — kiểu cũ so 416 sheet với bản trước: 0 lệch. Bắt buộc đã áp: mẫu chốt 1 khối không còn lỗi (chân sheet bắt đầu từ dòng có chữ; công thức chưa tính được → báo rõ); đoạn con không tên tuyến lẫn tên đoạn → chỉ ghi lý trình (không "None"); sheet phường không có tủ → tồn tại + dòng 0 tủ.
  - Sau khi sửa: test_dmts_phuong 33/33; test_dmts 42/42; Playwright kiểu phường 20/20, kiểu tủ 21/21.

## 7. Đồng bộ skill v1.3 (v3.2.1, 30/12/2026)
- File mẫu có thể là **workbook kết quả lần trước** (sheet nguồn + sheet biểu, vd "MẪU Danh mục tài sản theo tủ điều khiển - Nguyên Giá.xlsx"): lấy sheet biểu đầu tiên (có dòng tiêu đề STT / Tên tài sản) làm mẫu, ô "Tên tuyến đường" có thể là công thức; bỏ mọi sheet khác của file mẫu. Công thức cột T, tỉ lệ in, độ rộng cột theo sheet đó (mẫu mới: dòng TỔNG CỘNG không có công thức T, in 52%).
- Kiểu phường có ô "Điền đơn giá (S) và giá trị ước tính (T)"; bỏ chọn thì xoá đơn giá cột S và công thức cột T, báo cáo ghi "không điền".
- Tồn tại mới "Đoạn con thiếu tên đường" (cả 2 kiểu). Không còn báo: năm ghi chữ 4 chữ số ("1994") ở cột ngày lắp đặt; ô số lượng ghi "-" (coi là 0).
- Kiểm: nguồn Q10/Q11 VER 7 + mẫu Nguyên Giá: 404 tủ / 7 sheet, so từng ô với kết quả skill v1.3 = 0 lệch, cùng 7 tồn tại. test_dmts_phuong 40/40.
<!-- {% endraw %} -->
