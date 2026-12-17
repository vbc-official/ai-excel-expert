# Mẫu & Ví dụ thực tế: AI Excel Expert

Tài liệu này cung cấp bộ công thức mẫu, khung thiết kế Dashboard KPI, script tự động hóa và một ví dụ xử lý dữ liệu hoàn chỉnh bằng tiếng Việt.

---

## Mẫu 1: Bộ công thức Tra cứu, Tổng hợp & Làm sạch chuẩn

```excel
// 1. Tra cứu an toàn bằng XLOOKUP (Excel 365/2021+), trả về "Chưa có mã" nếu không thấy
=XLOOKUP(A2, DanhMuc!$A$2:$A$500, DanhMuc!$C$2:$C$500, "Chưa có mã")

// 2. Thay thế cho Excel cũ (2016/2019) bằng INDEX/MATCH
=IFERROR(INDEX(DanhMuc!$C$2:$C$500, MATCH(A2, DanhMuc!$A$2:$A$500, 0)), "Chưa có mã")

// 3. Tổng doanh thu theo Phòng ban (E2) và Tháng (F2) với SUMIFS
=SUMIFS(Data!$D$2:$D$1000, Data!$B$2:$B$1000, E2, Data!$C$2:$C$1000, ">="&DATE(2026,F2,1), Data!$C$2:$C$1000, "<="&EOMONTH(DATE(2026,F2,1),0))

// 4. Làm sạch tên nhân viên bị thừa khoảng trắng & sai hoa thường
=PROPER(TRIM(CLEAN(A2)))

// 5. Google Sheets: Lọc và tổng hợp top phòng ban bằng QUERY
=QUERY(Data!A1:E1000, "SELECT B, SUM(D) WHERE E = 'Đã thanh toán' GROUP BY B ORDER BY SUM(D) DESC", 1)
```

---

## Mẫu 2: Khung thiết kế KPI Dashboard & Gỡ lỗi nhanh

| Lỗi thường gặp | Nguyên nhân phổ biến | Cách xử lý triệt để |
| :--- | :--- | :--- |
| `#N/A` | Mã tra cứu khác kiểu (Text vs Number) hoặc có dấu cách ẩn | Bọc `TRIM(...)` hoặc nhân `*1` / nối `&""` cho đồng nhất kiểu |
| `#VALUE!` | Cộng trừ ô chứa text hoặc ngày tháng sai định dạng hệ thống | Kiểm tra bằng `ISNUMBER(A2)`, chuẩn hóa lại cột ngày |
| `#REF!` | Xóa cột/dòng nằm trong công thức tham chiếu trực tiếp | Dùng Excel Table (`tbl_BanHang[DoanhThu]`) hoặc `INDEX` |
| `#DIV/0!` | Mẫu số bằng `0` hoặc ô trống khi tính % tăng trưởng | `=IF(B2=0, 0, (C2-B2)/B2)` |

**Bố cục Dashboard chuẩn 1 màn hình (Executive View)**:
- **Hàng 1 (KPI Cards)**: Tổng Doanh thu | % Đạt mục tiêu | Chi phí | Lợi nhuận gộp (kèm mũi tên `▲/▼` so với tháng trước).
- **Cột trái (Slicers)**: Bộ lọc `Tháng/Quý`, `Chi nhánh`, `Nhân viên kinh doanh`.
- **Khu vực chính**: Biểu đồ đường (xu hướng 12 tháng) + Biểu đồ cột ngang (Top 5 sản phẩm) + Bảng chi tiết cảnh báo đơn quá hạn.

---

## Ví dụ thực tế (Worked Vietnamese Example)

**Tình huống**: Nhân viên văn phòng có sheet `BanHang` (cột A: `MaNV`, cột B: `TenNV` bị dính khoảng trắng, cột C: `NgayBan` đang bị lưu dạng text `"15/09/2026"`, cột D: `DoanhThu`). Cần: (1) chuẩn hóa tên và ngày, (2) tính tổng doanh thu tháng 09/2026 của từng nhân viên sang sheet `BaoCao`, (3) tránh lỗi `#N/A` khi tra cứu phòng ban từ sheet `NhanSu`.

**Giải pháp từng bước**:

1. **Làm sạch tại sheet `BanHang`** (thêm 2 cột phụ `E: TenChuan`, `F: NgayChuan`):
   - Ô `E2` (kéo xuống hết bảng):
     ```excel
     =PROPER(TRIM(B2))
     ```
   - Ô `F2` (chuyển text `DD/MM/YYYY` sang Date chuẩn Excel):
     ```excel
     =DATE(VALUE(RIGHT(C2,4)), VALUE(MID(C2,4,2)), VALUE(LEFT(C2,2)))
     ```
2. **Tổng hợp tại sheet `BaoCao`** (cột A là `MaNV`, cần lấy `PhongBan` ở cột B và `TongDoanhThu_T9` ở cột C):
   - Ô `B2` (tra cứu phòng ban từ `NhanSu!A2:C100`, ép kiểu text để tránh `#N/A`):
     ```excel
     =XLOOKUP(TRIM(A2&""), TRIM(NhanSu!$A$2:$A$100&""), NhanSu!$C$2:$C$100, "Chưa phân bổ")
     ```
   - Ô `C2` (tính tổng doanh thu tháng 09/2026):
     ```excel
     =SUMIFS(BanHang!$D$2:$D$500, BanHang!$A$2:$A$500, A2, BanHang!$F$2:$F$500, ">="&DATE(2026,9,1), BanHang!$F$2:$F$500, "<="&DATE(2026,9,30))
     ```
   - *Lưu ý*: Nếu Excel của bạn cài định dạng vùng Việt Nam/Pháp, hãy đổi dấu `,` thành `;` trong các công thức trên.
