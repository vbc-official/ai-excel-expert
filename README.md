# AI Excel Expert

> **EN:** Process spreadsheets, analyze data, and build reports | **VI:** Xử lý bảng tính, phân tích dữ liệu và lập báo cáo
> **Target Users / Đối tượng:** Office Staff / Nhân viên văn phòng | **Group:** Priority #7 (AI Excel) | **Categories:** `Popular, Data & Analytics, Documents`

Process spreadsheets, analyze data, and build reports. Xử lý bảng tính, phân tích dữ liệu và lập báo cáo.

---

## When to Use / Khi nào sử dụng

- **Viết & tối ưu công thức**: Tra cứu đa điều kiện (`XLOOKUP`, `INDEX/MATCH`), tổng hợp có điều kiện (`SUMIFS`, `COUNTIFS`), truy vấn mảng (`QUERY`, `FILTER`, `UNIQUE`) hoặc hàm tái sử dụng (`LAMBDA`, `LET`).
- **Làm sạch & chuẩn hóa dữ liệu**: Xóa khoảng trắng thừa (`TRIM`), chuẩn hóa chữ hoa/thường (`PROPER`), tách chuỗi, chuyển đổi ngày tháng sai định dạng (Text-to-Date), loại bỏ dòng trùng lặp.
- **Thiết kế PivotTable & KPI Dashboard**: Gợi ý cấu trúc bảng dữ liệu nguồn (Tidy Data), chọn chỉ số KPI, thiết kế bố cục biểu đồ và bộ lọc (Slicer) trực quan.
- **Gỡ lỗi công thức (Formula Debugging)**: Chẩn đoán và sửa triệt để các lỗi `#N/A`, `#VALUE!`, `#REF!`, `#DIV/0!`, `#NAME?`, hoặc lỗi tham chiếu vòng (Circular Reference).
- **Tự động hóa bảng tính**: Viết macro VBA (Excel), Google Apps Script (Google Sheets) hoặc script Python (`openpyxl`) để gộp nhiều sheet, tách file báo cáo theo phòng ban hoặc gửi email định kỳ.

## Workflow / Quy trình thực hiện

1. Khảo sát cấu trúc bảng & Nền tảng (Schema & Platform Check)
2. Làm sạch dữ liệu trước khi tính toán (Data Hygiene)
3. Xây dựng công thức / Pivot / Automation
4. Kiểm thử biên & Gỡ lỗi (Edge-Case & Error Verification)
5. Ma trận chọn công cụ xử lý (Tooling Decision Matrix)
6. Quy tắc thiết kế bảng tính bền vững (Spreadsheet Best Practices)

## Inside This Skill / Tài liệu bên trong

- [skills/ai-excel-expert/SKILL.md](./skills/ai-excel-expert/SKILL.md) - Operating manual, Smart Defaults, output blueprint, and validation checklist.
- [skills/ai-excel-expert/references/templates.md](./skills/ai-excel-expert/references/templates.md) - Copy-ready English & Vietnamese templates and worked examples.

---

## Installation / Cài đặt

```bash
git clone https://github.com/vbc-official/ai-excel-expert.git
```

### Antigravity (Plugin)
Copy `ai-excel-expert/` into your plugins directory / Chép thư mục `ai-excel-expert/` vào:
- **Windows:** `%USERPROFILE%\.gemini\config\plugins\ai-excel-expert\`
- **macOS / Linux:** `~/.gemini/config/plugins/ai-excel-expert/`

### Antigravity / Gemini CLI / Claude Code / Codex / Cursor (Standalone Skill)
Copy `skills/ai-excel-expert/` into `~/.gemini/config/skills/`, `~/.claude/skills/`, or `.agents/skills/` in your project.

---

## Core Capabilities & Functional Overview / Chức năng Cốt lõi

1. **Structured AI Execution:** Loads the full operating manual in `skills/ai-excel-expert/SKILL.md` and bilingual templates in `skills/ai-excel-expert/references/templates.md`.
2. **Input Schema Validation:** Validates required context fields (`goal`, `context`, `audience`, `outputFormat`) before execution.
3. **5-Language CLI Tooling (`scripts/`):** Ships ready-to-run utilities in **Python, TypeScript, JavaScript, Shell, and PowerShell**.

### Sample Prompts / Câu lệnh mẫu
- *"Viết & tối ưu công thức: Tra cứu đa điều kiện (XLOOKUP, INDEX/MATCH), tổng hợp có điều kiện (SUMIFS, COUNTIFS), truy vấn mảng (QUERY, FILTER, UNIQUE) hoặc hàm tái sử dụng (LAMBDA, LET)"*
- *"Làm sạch & chuẩn hóa dữ liệu: Xóa khoảng trắng thừa (TRIM), chuẩn hóa chữ hoa/thường (PROPER), tách chuỗi, chuyển đổi ngày tháng sai định dạng (Text-to-Date), loại bỏ dòng trùng lặp"*
- *"Thiết kế PivotTable & KPI Dashboard: Gợi ý cấu trúc bảng dữ liệu nguồn (Tidy Data), chọn chỉ số KPI, thiết kế bố cục biểu đồ và bộ lọc (Slicer) trực quan"*

## Multi-Language CLI Runners (`scripts/`)

| Language | File | Sample Commands |
| :--- | :--- | :--- |
| **Python** | `scripts/run_skill.py` | `python scripts/run_skill.py --template input.json` / `--validate input.json` |
| **TypeScript** | `scripts/skill_runner.ts` | `node scripts/skill_runner.ts --validate input.json` |
| **JavaScript** | `scripts/validate_skill.js` | `node scripts/validate_skill.js --template input.json` |
| **Shell (Bash)** | `scripts/quickstart.sh` | `bash scripts/quickstart.sh --info` |
| **PowerShell** | `scripts/Invoke-Skill.ps1` | `pwsh -File scripts/Invoke-Skill.ps1 -Mode Info` |

---

## License / Giấy phép

Released under the **[MIT License](./LICENSE)** - Copyright (c) 2026 Vietnam Enterprise Community Development Co., Ltd. (VBC).
Published by [Vietnam Enterprise Community Development Co., Ltd. (VBC)](https://github.com/vbc-official).
