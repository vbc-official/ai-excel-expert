import fs from "node:fs";
import path from "node:path";

export interface AiSkillSpec {
  slug: string;
  title: string;
  description: string;
  prompts: string[];
  requiredFields: string[];
}

export const SKILL_SPEC: AiSkillSpec = {
  "slug": "ai-excel-expert",
  "title": "AI Excel Expert - Process spreadsheets, analyze data, and build reports | Xử lý bảng tính, phân tích dữ liệu và lập báo cáo",
  "description": "Process spreadsheets, analyze data, and build reports. Xử lý bảng tính, phân tích dữ liệu và lập báo cáo. Target: Office Staff / Nhân viên văn phòng.",
  "prompts": [
    "Viết & tối ưu công thức: Tra cứu đa điều kiện (XLOOKUP, INDEX/MATCH), tổng hợp có điều kiện (SUMIFS, COUNTIFS), truy vấn mảng (QUERY, FILTER, UNIQUE) hoặc hàm tái sử dụng (LAMBDA, LET)",
    "Làm sạch & chuẩn hóa dữ liệu: Xóa khoảng trắng thừa (TRIM), chuẩn hóa chữ hoa/thường (PROPER), tách chuỗi, chuyển đổi ngày tháng sai định dạng (Text-to-Date), loại bỏ dòng trùng lặp",
    "Thiết kế PivotTable & KPI Dashboard: Gợi ý cấu trúc bảng dữ liệu nguồn (Tidy Data), chọn chỉ số KPI, thiết kế bố cục biểu đồ và bộ lọc (Slicer) trực quan"
  ],
  "requiredFields": [
    "goal",
    "context",
    "audience",
    "outputFormat"
  ]
};

export function createTemplate(): Record<string, string> {
  const out: Record<string, string> = {};
  for (const f of SKILL_SPEC.requiredFields) out[f] = "";
  return out;
}

export function validateInput(payload: Record<string, unknown>): { slug: string; ready: boolean; missing: string[] } {
  const missing = SKILL_SPEC.requiredFields.filter((f) => {
    const v = payload[f];
    return v === undefined || v === null || String(v).trim() === "";
  });
  return { slug: SKILL_SPEC.slug, ready: missing.length === 0, missing };
}

export function formatPromptChecklist(): string {
  return SKILL_SPEC.prompts.map((p, i) => `${i + 1}. [ ] ${p}`).join("\n");
}

if (process.argv[1] && process.argv[1].endsWith("skill_runner.ts")) {
  const args = process.argv.slice(2);
  const valIdx = args.indexOf("--validate");
  if (valIdx !== -1 && args[valIdx + 1]) {
    const parsed = JSON.parse(fs.readFileSync(path.resolve(args[valIdx + 1]), "utf8")) as Record<string, unknown>;
    console.log(JSON.stringify(validateInput(parsed), null, 2));
  } else {
    console.log(JSON.stringify({ slug: SKILL_SPEC.slug, title: SKILL_SPEC.title, fields: SKILL_SPEC.requiredFields }, null, 2));
  }
}
