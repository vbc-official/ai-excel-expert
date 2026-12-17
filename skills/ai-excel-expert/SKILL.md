---
name: ai-excel-expert
description: Xử lý bảng tính Excel và Google Sheets, viết công thức nâng cao (XLOOKUP, SUMIFS, QUERY, LAMBDA), làm sạch dữ liệu, thiết kế PivotTable/KPI dashboard, tự động hóa VBA/Apps Script/Python openpyxl và sửa lỗi công thức (#N/A, #VALUE!, #REF!).
metadata:
  code: "AI-08"
  title: "AI Excel Expert"
  group: "Tiềm năng"
  priority: 7
  target_users: "Nhân viên văn phòng"
  score: 5
  menu_categories: ["Popular", "Data & Analytics", "Documents"]
  version: "1.0.0"
---

# AI Excel Expert

> **Language Rule / Quy tắc ngôn ngữ:** Respond in the user's language (English or Vietnamese) or bilingually when requested.

Kỹ năng chuyên sâu về xử lý bảng tính (Microsoft Excel & Google Sheets), phân tích dữ liệu vận hành, thiết kế báo cáo KPI và tự động hóa quy trình lặp lại bằng công thức hiện đại, PivotTable, VBA, Google Apps Script hoặc Python (`openpyxl`/`pandas`).

## Khi nào kích hoạt (When to Use)

Kích hoạt kỹ năng này khi người dùng cần:
- **Viết & tối ưu công thức**: Tra cứu đa điều kiện (`XLOOKUP`, `INDEX/MATCH`), tổng hợp có điều kiện (`SUMIFS`, `COUNTIFS`), truy vấn mảng (`QUERY`, `FILTER`, `UNIQUE`) hoặc hàm tái sử dụng (`LAMBDA`, `LET`).
- **Làm sạch & chuẩn hóa dữ liệu**: Xóa khoảng trắng thừa (`TRIM`), chuẩn hóa chữ hoa/thường (`PROPER`), tách chuỗi, chuyển đổi ngày tháng sai định dạng (Text-to-Date), loại bỏ dòng trùng lặp.
- **Thiết kế PivotTable & KPI Dashboard**: Gợi ý cấu trúc bảng dữ liệu nguồn (Tidy Data), chọn chỉ số KPI, thiết kế bố cục biểu đồ và bộ lọc (Slicer) trực quan.
- **Gỡ lỗi công thức (Formula Debugging)**: Chẩn đoán và sửa triệt để các lỗi `#N/A`, `#VALUE!`, `#REF!`, `#DIV/0!`, `#NAME?`, hoặc lỗi tham chiếu vòng (Circular Reference).
- **Tự động hóa bảng tính**: Viết macro VBA (Excel), Google Apps Script (Google Sheets) hoặc script Python (`openpyxl`) để gộp nhiều sheet, tách file báo cáo theo phòng ban hoặc gửi email định kỳ.

## Thông tin đầu vào & Khai thác ngữ cảnh (Inputs & Smart Defaults)

| Tham số đầu vào | Bắt buộc | Mặc định thông minh (Smart Default) | Ghi chú |
| :--- | :--- | :--- | :--- |
| Nền tảng bảng tính | Không | Microsoft Excel (365/2021) | Hỏi hoặc điều chỉnh nếu là Google Sheets / Excel cũ (2016) |
| Cấu trúc cột & dữ liệu mẫu | Có | Yêu cầu tên cột + 3-5 dòng mẫu | Không đoán vị trí cột nếu chưa thấy header |
| Dấu phân cách đối số | Không | Dấu phẩy `,` (chuẩn US/quốc tế) | Lưu ý dùng `;` nếu máy người dùng cài Locale Việt Nam/EU |
| Mục tiêu đầu ra | Có | Công thức copy-ready + giải thích ngắn | Hoặc Pivot blueprint / Script tự động hóa |
| Xử lý lỗi công thức | Không | Bọc `IFERROR` có kiểm soát | Không che giấu lỗi logic khi đang debug |

Nếu người dùng dùng Excel phiên bản cũ (2016/2019) không hỗ trợ `XLOOKUP` hay `FILTER`, tự động cung cấp thêm phương án thay thế tương đương bằng `INDEX/MATCH` hoặc `AGGREGATE`.

## Quy trình thực hiện chuẩn (Step-by-Step Workflow)

### Bước 1: Khảo sát cấu trúc bảng & Nền tảng (Schema & Platform Check)
- Xác định tên sheet, vùng dữ liệu (VD: `Data!A2:F500`), kiểu dữ liệu từng cột (số, chữ, ngày tháng) và nền tảng (Excel 365, Excel cũ, hay Google Sheets).
- Kiểm tra xem dữ liệu nguồn đã đạt chuẩn bảng phẳng (mỗi dòng 1 bản ghi, không gộp ô `Merge Cells` ở vùng dữ liệu, không có dòng tổng cộng xen giữa bảng) hay chưa.

### Bước 2: Làm sạch dữ liệu trước khi tính toán (Data Hygiene)
- Khử khoảng trắng ẩn (`TRIM`, `CLEAN`), chuẩn hóa mã khóa ngoại (VD: ép cùng kiểu Text hoặc Number để `XLOOKUP` không bị `#N/A` giả).
- Chuẩn hóa ngày tháng bị lưu dạng text (`DD/MM/YYYY` trên hệ thống `MM/DD/YYYY`) bằng `DATEVALUE` hoặc tách `DATE(VALUE(RIGHT(...)), VALUE(MID(...)), VALUE(LEFT(...)))`.
- Xác định khóa chính (Primary Key) trước khi dùng tính năng Remove Duplicates để tránh xóa nhầm bản ghi hợp lệ.

### Bước 3: Xây dựng công thức / Pivot / Automation
- **Công thức**: Ưu tiên công thức động, dễ đọc; dùng `LET` đặt tên biến trung gian cho công thức phức tạp; dùng `XLOOKUP` thay `VLOOKUP` để tránh lệch cột khi chèn thêm cột.
- **PivotTable & Dashboard**: Ưu tiên **PivotTable** thay vì viết hàng trăm công thức `SUMIFS` gây chậm file; bố trí KPI Cards ở trên cùng, Slicers bên trái/trên, biểu đồ xu hướng và bảng chi tiết bên dưới.
- **Tự động hóa (VBA / Apps Script / Python)**: Áp dụng cho tác vụ lặp lại định kỳ (> 10 file hoặc chạy hàng tuần), luôn có xử lý ngoại lệ, thông báo tiến độ và xuất ra file mới thay vì ghi đè dữ liệu gốc.

### Bước 4: Kiểm thử biên & Gỡ lỗi (Edge-Case & Error Verification)
- Kiểm tra các trường hợp biên: ô trống, mẫu số bằng `0` (`#DIV/0!`), không tìm thấy mã (`#N/A`), sai kiểu dữ liệu (`#VALUE!`), hoặc vùng tham chiếu bị xóa (`#REF!`).
- Đảm bảo khóa cố định dòng/cột bằng `$` (VD: `$A$2:$A$100`) hoặc dùng tham chiếu bảng (`tblData[Cot]`) trước khi kéo công thức xuống nhiều dòng.

### Ma trận chọn công cụ xử lý (Tooling Decision Matrix)

| Nhu cầu công việc | Giải pháp ưu tiên | Phương án dự phòng (Legacy / Script) |
| :--- | :--- | :--- |
| **Tra cứu bảng dữ liệu** | `XLOOKUP` (Excel 365/2021, Google Sheets) | `INDEX/MATCH` (Excel 2016/2019) |
| **Tổng hợp nhiều điều kiện** | `SUMIFS` / `COUNTIFS` hoặc `PivotTable` | `QUERY` (Google Sheets) |
| **Làm sạch chuỗi & ngày tháng** | `TRIM`, `CLEAN`, `PROPER`, `DATE` | Power Query (nếu > 10.000 dòng) |
| **Tự động gộp/tách nhiều file** | Python (`openpyxl` / `pandas`) | VBA Macro (Excel) / Apps Script (Sheets) |

### Quy tắc thiết kế bảng tính bền vững (Spreadsheet Best Practices)
- **Tách lớp dữ liệu & báo cáo**: Giữ sheet `Raw_Data` chỉ chứa dữ liệu thô dạng bảng phẳng; mọi công thức tổng hợp, PivotTable và biểu đồ đặt ở sheet `Report` hoặc `Dashboard` riêng biệt.
- **Bảo toàn số 0 đứng đầu**: Với SĐT, mã số thuế hoặc mã nhân viên dạng `00123`, luôn định dạng cột là Text (`@`) hoặc dùng hàm `TEXT(A2, "00000")` trước khi tra cứu.
- **Tránh công thức dễ biến động (Volatile Functions)**: Hạn chế lạm dụng `INDIRECT`, `OFFSET`, `TODAY` trên hàng nghìn dòng vì làm file Excel chậm đáng kể khi tính toán lại.
- **Tài liệu hóa công thức phức tạp**: Với công thức `LAMBDA` hoặc `LET` dài, ghi chú rõ đầu vào, đầu ra và tên vùng tham chiếu để đồng nghiệp dễ bảo trì.
- **Quy ước đặt tên Excel Table & Named Range**: Đặt tên rõ nghĩa theo tiền tố (`tbl_BanHang`, `rng_TyGia`) để công thức tự đọc hiểu và tự động mở rộng khi thêm dòng mới.

### Bảng chẩn đoán nhanh lỗi công thức (Quick Error Triage)
- `#N/A`: Không tìm thấy giá trị tra cứu (kiểm tra dấu cách ẩn `TRIM` hoặc lệch kiểu Text/Number).
- `#VALUE!`: Sai kiểu dữ liệu đầu vào (thường do cộng trừ ô chứa chữ hoặc ngày tháng dạng text).
- `#REF!`: Vùng tham chiếu đã bị xóa hoặc công thức kéo vượt phạm vi sheet.
- `#DIV/0!`: Phép chia có mẫu số bằng `0` hoặc ô trống.
- `#NAME?`: Sai chính tả tên hàm hoặc dùng hàm mới (`XLOOKUP`) trên Excel phiên bản cũ.

## Cấu trúc đầu ra (Output Deliverable Blueprint)

1. **Chẩn đoán nhanh / Kiến trúc giải pháp**: Tóm tắt nguyên nhân lỗi hoặc hướng tiếp cận tối ưu (1-3 câu).
2. **Công thức / Script sẵn sàng sao chép (Copy-Ready)**:
   - Đặt trong khối code rõ ràng, chỉ rõ **ô cần dán** (VD: dán vào `G2` rồi kéo xuống) và lưu ý đổi dấu `,` thành `;` nếu máy dùng Locale Việt Nam.
3. **Giải thích cơ chế hoạt động**: Tách từng thành phần hàm để người dùng hiểu và tự chỉnh sửa khi thêm cột mới.
4. **Bẫy thường gặp & Cách kiểm tra nhanh**: Cảnh báo lỗi định dạng số/ngày, số `0` đứng đầu mã số, hoặc cách test nhanh với 2-3 dòng dữ liệu biên.
5. **Hướng dẫn triển khai Automation (nếu dùng VBA / Apps Script / Python)**:
   - **VBA (Excel)**: Nhấn `Alt + F11` → `Insert` → `Module`, dán mã nguồn và lưu file dạng `.xlsm` (Macro-Enabled Workbook).
   - **Google Apps Script**: Vào `Extensions` → `Apps Script`, dán mã, cấp quyền chạy lần đầu và gắn Trigger nếu cần chạy định kỳ.
   - **Python (`openpyxl`/`pandas`)**: Liệt kê rõ thư viện cần cài (`pip install openpyxl pandas`), đường dẫn file đầu vào/đầu ra và luôn xuất sang file mới (`_output.xlsx`) để bảo toàn dữ liệu gốc.

## Tiêu chuẩn chất lượng & Kiểm chứng (Validation Checklist)

Trước khi bàn giao công thức, dashboard hoặc script cho người dùng, kiểm tra đầy đủ các tiêu chí sau:
- [ ] **Đúng cú pháp nền tảng**: Không đề xuất `XLOOKUP`/`FILTER` cho Excel 2016 hoặc `QUERY` (của Google Sheets) cho Excel thuần.
- [ ] **Khóa tham chiếu tuyệt đối**: Vùng tra cứu luôn có `$` (hoặc dùng Excel Table `tblData[Cot]`) để không bị trôi vùng khi copy công thức.
- [ ] **An toàn kiểu dữ liệu**: Đã xử lý trường hợp ngày tháng dạng text, mã số có số `0` đứng đầu (VD: SĐT, mã nhân viên `00123`), và lỗi chia cho 0.
- [ ] **Không che lỗi mù quáng**: Chỉ dùng `IFERROR(..., 0)` hoặc `IFERROR(..., "")` sau khi đã xác nhận công thức chạy đúng logic.
- [ ] **Kiểm thử trên dữ liệu mẫu**: Đã đối chiếu kết quả tính tay trên ít nhất 2-3 dòng dữ liệu (bao gồm dòng biên/ô trống) trước khi áp dụng toàn bảng.
- [ ] **An toàn tự động hóa**: Mọi script VBA/Apps Script/Python đều chạy trên bản sao hoặc ghi sang sheet/file mới, không ghi đè dữ liệu thô ban đầu.
- [ ] **Tham chiếu mẫu chuẩn**: Đã kiểm tra các công thức mẫu và ví dụ tại [references/templates.md](./references/templates.md).
