# AI Excel Expert

> **Xử lý bảng tính, phân tích dữ liệu và lập báo cáo.** - Dành cho **Nhân viên văn phòng** | Phân nhóm: **Ưu tiên #7 (AI Excel)** | Danh mục: `Popular, Data & Analytics, Documents`

Xử lý bảng tính, phân tích dữ liệu và lập báo cáo.

---

## Khi nào sử dụng (When to Use)

- **Viết & tối ưu công thức**: Tra cứu đa điều kiện (`XLOOKUP`, `INDEX/MATCH`), tổng hợp có điều kiện (`SUMIFS`, `COUNTIFS`), truy vấn mảng (`QUERY`, `FILTER`, `UNIQUE`) hoặc hàm tái sử dụng (`LAMBDA`, `LET`).
- **Làm sạch & chuẩn hóa dữ liệu**: Xóa khoảng trắng thừa (`TRIM`), chuẩn hóa chữ hoa/thường (`PROPER`), tách chuỗi, chuyển đổi ngày tháng sai định dạng (Text-to-Date), loại bỏ dòng trùng lặp.
- **Thiết kế PivotTable & KPI Dashboard**: Gợi ý cấu trúc bảng dữ liệu nguồn (Tidy Data), chọn chỉ số KPI, thiết kế bố cục biểu đồ và bộ lọc (Slicer) trực quan.
- **Gỡ lỗi công thức (Formula Debugging)**: Chẩn đoán và sửa triệt để các lỗi `#N/A`, `#VALUE!`, `#REF!`, `#DIV/0!`, `#NAME?`, hoặc lỗi tham chiếu vòng (Circular Reference).
- **Tự động hóa bảng tính**: Viết macro VBA (Excel), Google Apps Script (Google Sheets) hoặc script Python (`openpyxl`) để gộp nhiều sheet, tách file báo cáo theo phòng ban hoặc gửi email định kỳ.

## Quy trình thực hiện (Workflow)

1. Khảo sát cấu trúc bảng & Nền tảng (Schema & Platform Check)
2. Làm sạch dữ liệu trước khi tính toán (Data Hygiene)
3. Xây dựng công thức / Pivot / Automation
4. Kiểm thử biên & Gỡ lỗi (Edge-Case & Error Verification)
5. Ma trận chọn công cụ xử lý (Tooling Decision Matrix)
6. Quy tắc thiết kế bảng tính bền vững (Spreadsheet Best Practices)

## Tài liệu bên trong

- [skills/ai-excel-expert/SKILL.md](./skills/ai-excel-expert/SKILL.md) - Hướng dẫn vận hành, Smart Defaults, cấu trúc đầu ra và Checklist kiểm chứng.
- [skills/ai-excel-expert/references/templates.md](./skills/ai-excel-expert/references/templates.md) - Biểu mẫu copy-ready & ví dụ thực tế tiếng Việt.

---

## Cài đặt (Installation)

```bash
git clone https://github.com/vbc-official/ai-excel-expert.git
```

### Antigravity (dạng Plugin)
Chép thư mục `ai-excel-expert/` vào:
- **Windows:** `%USERPROFILE%\.gemini\config\plugins\ai-excel-expert\`
- **macOS / Linux:** `~/.gemini/config/plugins/ai-excel-expert/`

### Antigravity / Gemini CLI / Claude Code / Codex / Cursor (dạng Skill độc lập)
Chép thư mục `skills/ai-excel-expert/` vào thư mục skills tương ứng (`~/.gemini/config/skills/`, `~/.claude/skills/`, hoặc `.agents/skills/` trong dự án).

---

## Giấy phép

Phát hành theo giấy phép **[MIT License](./LICENSE)** - Copyright (c) 2026 Vietnam Enterprise Community Development Co., Ltd. (Cộng đồng Doanh nghiệp Việt Nam).
Thuộc bộ sưu tập [vbc-official/ai-skills](https://github.com/vbc-official/ai-skills).
