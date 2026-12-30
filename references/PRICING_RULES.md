# Quy Tắc Bóc Diện Tích, Đơn Giá & JSON Schema — Skill Báo Giá

## 1. Đơn giá tham chiếu mặc định (theo mẫu `261228-BAO GIA THIET KE NOXH_QĐ02.xlsx`)

| Giai đoạn | Đơn giá mặc định (VND/m²) | Ghi chú phạm vi |
| --- | ---: | --- |
| Thiết kế cơ sở (`TKCS`) | `4,000` | Mô hình kiểm tra tổng thể, MB kết cấu, chi tiết điển hình, thuyết minh, Revit LOD 200 |
| Thiết kế bản vẽ thi công (`TKBVTC`) | `6,000` | Hồ sơ TKKT/TKBVTC, Revit LOD 300 (không bao gồm detail thép & trình bày layout) |
| **Tổng (`TKCS + TKBVTC`)** | **`10,000`** | Chưa bao gồm xuất hóa đơn; ký HĐ khoán việc cộng thêm `12%` |

*(Lưu ý: Nếu người dùng chọn file mẫu khác hoặc cung cấp đơn giá mới, **luôn ưu tiên đơn giá mới** của người dùng/file mẫu đang dùng.)*

---

## 2. Quy tắc hệ số quy đổi diện tích

| Loại tầng / hạng mục | Hệ số (`D`) | Ghi chú chuẩn |
| --- | ---: | --- |
| Tầng hầm (`Hầm 1`, `Hầm 2`, ...) | `1.0` | Luôn đối chiếu diện tích bảng Phụ lục với kích thước mặt bằng hầm |
| Tầng 1, tầng lửng, khối đế có mặt bằng khác nhau | `1.0` | Không giảm hệ số nếu công năng/lưới cột khác tầng trên |
| Tầng đầu tiên của dãy tầng điển hình | `1.0` | Ghi chú: `Tầng điển hình T<m>-T<n> (tầng đầu)` |
| Các tầng điển hình lặp lại (từ tầng thứ 2 trở đi) | `0.3` | Ghi chú: `Tầng điển hình` |
| Tầng tum, sân thượng, mái, nắp thang máy | `1.0` | Ghi đúng tên như hồ sơ kiến trúc |
| Block / tháp điển hình thứ 2 trở đi | `+0.3` | **Chỉ** áp dụng khi bảng diện tích gốc mới tính cho `1` block |

---

## 3. Cấu trúc JSON đầu vào cho `scripts/build_baogia_excel.ps1`

```json
{
  "project_title": "THE AN HOI AN COAST (SHIZUKU) - TỔ HỢP CĂN HỘ CAO CẤP, THƯƠNG MẠI VÀ DỊCH VỤ",
  "client": "Công ty Cổ phần Tập đoàn The An",
  "scale": "2 hầm + 1 lửng + 20 tầng nổi + tum (2 tháp chung khối đế)",
  "source_ref": "261118_SHIZUKU_PRE-CONCEPT.pdf (18/11/2026)",
  "pdf_printed_total": 137579,
  "pdf_total_source_page": "Tr.31",
  "raw_total_note": "Khớp tổng 137.579 m2 tại Phụ lục tr.31 (không trừ thang máy, thang bộ)",
  "conv_total_note": "Bảng tr.31 đã gộp tổng 2 tháp (không nhân thêm hệ số block 0.3)",
  "extra_block_factor": 0.0,
  "tkcs_unit_price": 4000,
  "tkbvtc_unit_price": 6000,
  "footer_note_1": "Nguồn số liệu: 261118_SHIZUKU_PRE-CONCEPT.pdf (Phụ lục tr.31).",
  "footer_note_2": "Lưu ý: (1) Dùng cột không trừ thang máy, thang bộ. (2) Ghi rõ các sai lệch cần xác nhận nếu có.",
  "bg_note_1": "- Diện tích sàn gốc (không trừ thang máy, thang bộ): 137.579 m2; diện tích quy đổi tính phí (hệ số 0.3): 66.512,2 m2.",
  "bg_note_2": "- Lưu ý cần xác nhận: ...",
  "rows": [
    { "type": "section", "code": "A", "name": "PHẦN NGẦM (KHỐI HẦM)" },
    { "type": "data", "stt": 1, "name": "Tầng hầm 2", "area": 450, "factor": 1.0, "qty": 1, "note": "Theo Phụ lục tr.31", "source_page": "Tr.31 (ĐC tr.11)" },
    { "type": "section", "code": "B", "name": "PHẦN THÂN (TẦNG NỔI)" },
    { "type": "data", "stt": 1, "name": "Tầng 1", "area": 7146, "factor": 1.0, "qty": 1, "note": "", "source_page": "Tr.31" }
  ]
}
```
