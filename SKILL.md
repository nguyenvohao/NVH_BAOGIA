---
name: NVH_BAOGIA
description: >-
  Quy trình chuẩn lập báo giá thiết kế kết cấu (TKCS / TKKT / TKBVTC) từ file
  mẫu Excel công ty và hồ sơ dự án (PDF/DOCX/XLSX). Tự động bóc diện tích sàn,
  áp hệ số tầng điển hình, đối chiếu chéo số liệu PDF, sinh file Excel giữ nguyên
  định dạng bằng Excel COM và kiểm tra trực quan trước khi bàn giao. Kích hoạt
  khi người dùng yêu cầu: lập báo giá, soạn báo giá thiết kế, báo giá kết cấu,
  báo giá theo mẫu, tính phí thiết kế từ PDF dự án.
---

# Skill: Lập Báo Giá Thiết Kế Kết Cấu (`NVH_BAOGIA`)

Quy trình 7 bước chuẩn hóa để lập bảng báo giá thiết kế kết cấu nhanh, chính xác, **giữ nguyên 100% định dạng mẫu công ty** và **không bao giờ bỏ sót sai lệch số liệu trong hồ sơ gốc**.

---

## Đầu vào & Đầu ra mặc định

- **File mẫu báo giá mặc định (đóng gói kèm skill):** `./templates/mau_baogia_noxh.xlsx` *(bản gốc từ `261228-BAO GIA THIET KE NOXH_QĐ02.xlsx`)*
  - Có thể truyền đường dẫn file mẫu riêng của người dùng để ghi đè nếu muốn.
  - Thư mục mẫu mở rộng nội bộ (nếu có): `G:\My Drive\1.TAI LIEU\70. AI\AI BAO GIA` (`261121-BAO GIA THIET KE VAN PHONG DEO CA.xlsx`, `THO.A.xlsx`)
- **Thư mục hồ sơ dự án đầu vào:** Do người dùng cung cấp (ví dụ: `G:\My Drive\5. DU AN NAM 2026\000. DON GIA VA CHI PHI DU AN COMPANY B&H Co.Ltd\01. BAO GIA DU AN`)
- **Thư mục xuất kết quả:** `G:\My Drive\1.TAI LIEU\70. AI\AI BAO GIA\RESULT`
- **Quy tắc đặt tên file xuất:**
  `YYMMDD-BAO GIA THIET KE <TEN DU AN>.xlsx`

---

## Quy trình thực hiện (7 bước)

### Bước 1 — Xác nhận đầu vào & copy bản làm việc về `scratch`
1. Liệt kê thư mục mẫu, thư mục dự án và thư mục `RESULT` để xác nhận đúng tên file và phần mở rộng (`.xlsx`, `.pdf`, `.docx`).
2. Copy file mẫu Excel và file hồ sơ PDF về thư mục `scratch` để xử lý nhanh, **không bao giờ ghi đè trực tiếp lên file mẫu gốc**.

### Bước 2 — Đọc cấu trúc & công thức file mẫu
1. Đọc file mẫu `.xlsx` (bằng `read_file` chế độ `data` + `formulas`, hoặc script Python đọc `xl/worksheets/sheet*.xml`).
2. Ghi nhận đầy đủ:
   - Tên các sheet hiển thị và sheet ẩn (ví dụ: `BAO GIA THIET KE`, `Dien tich`).
   - Đơn giá mặc định theo giai đoạn (xem [PRICING_RULES.md](./references/PRICING_RULES.md)).
   - Phạm vi công việc, ghi chú pháp lý/hợp đồng (thuế/hóa đơn, cộng thêm `%` nếu ký hợp đồng khoán việc, phí thay đổi lần 2).
   - Công thức liên kết giữa sheet `BAO GIA THIET KE` và sheet `Dien tich`.

### Bước 3 — Trích xuất thông tin dự án từ PDF
1. Đọc lướt toàn bộ PDF ở `MediaResolution: "low"` (chia theo cụm ~10 trang/lần) để định vị:
   - **Trang bìa:** Tên dự án, Chủ đầu tư, ngày lập hồ sơ, giai đoạn (`Pre-Concept` / `Concept` / `TKCS` / ...).
   - **Trang mặt bằng:** Số tầng hầm, tầng nổi, khối đế, số tháp/block, kích thước lưới trục chính.
   - **Trang Phụ lục / Bảng diện tích chi tiết:** Bảng diện tích từng tầng.
2. Đọc lại riêng **trang bảng diện tích** và **trang mặt bằng hầm / tầng điển hình** ở `MediaResolution: "high"` để đảm bảo đọc chính xác từng chữ số.

### Bước 4 — Bóc diện tích & Kiểm tra chéo (Critical Audit)
1. **Ưu tiên cột diện tích *không trừ cụm thang máy, thang bộ*** (diện tích sàn kết cấu). Chỉ dùng cột đã trừ nếu người dùng yêu cầu rõ.
2. **Cấm nhẩm tay:** Dùng Python tính tổng diện tích từng tầng và đối chiếu với tổng in trong PDF.
3. **Kiểm tra chéo hình học ↔ bảng biểu:**
   - Ước lượng diện tích bao ngoài từ kích thước lưới trục trên mặt bằng (`L × B`).
   - Nếu số liệu bảng Phụ lục chênh lệch lớn so với mặt bằng (ví dụ: bảng ghi `Tầng hầm 2 = 450 m²` nhưng mặt bằng Hầm 2 rộng `~9,989 m²`):
     - Giữ số theo bảng Phụ lục làm số liệu tạm tính (không tự ý bịa lại), **và**
     - Ghi chú cảnh báo rõ ràng ngay trong cột `Ghi chú` của sheet `Dien tich`, dòng ghi chú dưới bảng `BAO GIA THIET KE`, và trong báo cáo trả lời người dùng để xác nhận lại với CĐT/Kiến trúc khi chốt hợp đồng.

### Bước 5 — Áp hệ số quy đổi tính phí
Áp dụng đúng quy tắc trong [PRICING_RULES.md](./references/PRICING_RULES.md):
- **Tầng riêng biệt / tầng đầu tiên của nhóm điển hình / tầng hầm / khối đế / tầng tum / nắp thang máy:** Hệ số `1.0`.
- **Tầng điển hình lặp lại (từ tầng thứ 2 trở đi có cùng diện tích & mặt bằng):** Hệ số `0.3` (ghi chú `Tầng điển hình`).
- **Block/tháp điển hình lặp lại:** **Chỉ** nhân thêm hệ số block `0.3` khi bảng diện tích gốc mới tính cho `1` block và dự án có từ `2` block giống nhau trở lên. Nếu bảng đã gộp tổng cả `2` tháp → **không** nhân thêm.

### Bước 6 — Sinh file Excel bằng script PowerShell Excel COM
1. Tạo file JSON đầu vào mô tả thông tin dự án và danh sách từng tầng (theo mẫu schema trong [PRICING_RULES.md](./references/PRICING_RULES.md)).
2. Chạy script tái sử dụng [build_baogia_excel.ps1](./scripts/build_baogia_excel.ps1):
   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File "<path>\scripts\build_baogia_excel.ps1" `
     -TemplatePath "<template.xlsx>" `
     -DataJsonPath "<project_data.json>" `
     -OutputPath "G:\My Drive\1.TAI LIEU\70. AI\AI BAO GIA\RESULT\<ten_file>.xlsx"
   ```
3. Script tự động:
   - Giữ nguyên định dạng, màu sắc, border, ghi chú và sheet ẩn của file mẫu.
   - Đổ bảng diện tích + công thức `=PRODUCT(C:E)`, `=SUM(...)`, cột **`Nguồn (Trang PDF)`** (cột `H`) cho từng tầng.
   - Chèn dòng **`CHECK LỆCH SO VỚI TỔNG IN TRONG PDF`** tự động (`KHỚP` nền xanh / `LỆCH! CẦN KIỂM TRA LẠI` nền đỏ — chữ đậm tối màu, dễ đọc khi in trắng đen).
   - Liên kết trực tiếp diện tích quy đổi sang sheet `BAO GIA THIET KE`, thêm dòng `TỔNG CỘNG`.
   - Merge tiêu đề nhóm `B:H`, bật `WrapText`, tăng `RowHeight` đủ thoáng, cấu hình trang in `Landscape 1×1`.
   - Gọi `CalculateFull()` và in ra stdout các con số kiểm chứng kèm kết quả `PDF_CHECK`.

### Bước 7 — Kiểm tra trực quan (Visual Gate) & Bàn giao
1. **Bắt buộc** kiểm tra trực quan cả 2 sheet (`BAO GIA THIET KE` và `Dien tich`) bằng `read_file` với `ContentLayers: ["visual"]` để phát hiện:
   - Chữ bị cắt trái/phải/trên/dưới.
   - Lỗi công thức (`#REF!`, `#VALUE!`, `#NAME?`, `###`).
   - Dòng tổng cộng lệch hàng hoặc thiếu border.
2. Nếu có lỗi hiển thị → sửa lại `RowHeight` / `ColumnWidth` / `Merge` và kiểm tra trực quan lại.
3. Xác nhận file đích tồn tại trong `G:\My Drive\1.TAI LIEU\70. AI\AI BAO GIA\RESULT` (`Get-Item`, dung lượng > 0).
4. Trả lời ngắn gọn cho người dùng gồm:
   - Link `file:///` bấm mở trực tiếp file kết quả.
   - Tóm tắt thông tin dự án, diện tích gốc, diện tích quy đổi và bảng tổng hợp báo giá.
   - Mọi điểm cần xác nhận với CĐT/Kiến trúc (đặc biệt các chênh lệch số liệu PDF nếu có).

---

## Checklist nghiệm thu nhanh trước khi gửi kết quả

- [ ] File mẫu gốc không bị chỉnh sửa.
- [ ] Tổng diện tích gốc (`SUM` cột C) khớp tổng in trên PDF (hoặc nêu rõ lý do nếu khác).
- [ ] Mọi dòng tính toán đều dùng công thức Excel thật (`PRODUCT`, `SUM`, `D*C`, tham chiếu `'Dien tich'!F...`), không điền số chết.
- [ ] Đã kiểm tra có nhân nhầm hệ số block `0.3` hai lần hay không.
- [ ] Đã kiểm tra trực quan (`visual`) cả 2 sheet — không cắt chữ, không lỗi `###`.
- [ ] Ghi rõ trạng thái **chưa bao gồm xuất hóa đơn** và điều khoản cộng thêm (`12%` khoán việc nếu mẫu có).
- [ ] Mọi con số bất thường (ví dụ hầm quá nhỏ so với mặt bằng) đã được gắn cờ cảnh báo rõ ràng.
