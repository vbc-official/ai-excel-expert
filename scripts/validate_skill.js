#!/usr/bin/env node
"use strict";

const fs = require("fs");
const path = require("path");
const SKILL_SPEC = {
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

function buildTemplate() {
  const tpl = {};
  for (const f of SKILL_SPEC.requiredFields) tpl[f] = "";
  return tpl;
}

function validateInput(payload) {
  const missing = SKILL_SPEC.requiredFields.filter((f) => payload[f] === undefined || payload[f] === null || String(payload[f]).trim() === "");
  return { slug: SKILL_SPEC.slug, ready: missing.length === 0, missing };
}

if (require.main === module) {
  const args = process.argv.slice(2);
  const tplIdx = args.indexOf("--template");
  if (tplIdx !== -1 && args[tplIdx + 1]) {
    fs.writeFileSync(path.resolve(args[tplIdx + 1]), JSON.stringify(buildTemplate(), null, 2) + "\n", "utf8");
  } else {
    console.log(JSON.stringify({ slug: SKILL_SPEC.slug, title: SKILL_SPEC.title, fields: SKILL_SPEC.requiredFields }, null, 2));
  }
}
module.exports = { SKILL_SPEC, buildTemplate, validateInput };
