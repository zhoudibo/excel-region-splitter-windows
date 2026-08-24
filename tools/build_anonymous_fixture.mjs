import fs from "node:fs/promises";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = "tests/fixtures";
await fs.mkdir(outputDir, { recursive: true });
const workbook = Workbook.create();

const mapping = workbook.worksheets.add("对应关系");
mapping.getRange("A1:B4").values = [
  ["目标区域", "负责人"],
  ["华北一区", "经理甲"],
  ["华北二区", "经理乙"],
  ["华东一区", "经理丙"],
];

const sales = workbook.worksheets.add("多行表头销售");
sales.mergeCells("A1:E1");
sales.getRange("A1").values = [["2026 年度销售明细"]];
sales.mergeCells("A2:E2");
sales.getRange("A2").values = [["测试数据｜所有名称均为匿名示例"]];
sales.getRange("A3:E9").values = [
  ["地区", "地区经理", "产品", "销售额", "达成率"],
  ["华北一区", "经理甲", "产品A", 1200, 1.05],
  ["华北二区", "经理乙", "产品B", 900, 0.82],
  ["华东一区", "经理丙", "产品C", 1500, 1.12],
  ["", "经理甲/经理乙", "共享产品", 300, 0.95],
  ["华北一区", "经理甲", "产品D", 600, 0.76],
  ["总计", "", "", null, null],
];
sales.getRange("D9").formulas = [["=SUM(D4:D8)"]];
sales.getRange("D4:D9").format.numberFormat = "#,##0";
sales.getRange("E4:E9").format.numberFormat = "0%";

const report = workbook.worksheets.add("单Sheet多表");
report.mergeCells("A1:E1");
report.getRange("A1").values = [["区域经营解读"]];
report.getRange("A3:D6").values = [
  ["地区", "经理", "产品", "金额"],
  ["华北一区", "经理甲", "产品A", 100],
  ["华北二区", "经理乙", "产品B", 200],
  ["华东一区", "经理丙", "产品C", 300],
];
report.getRange("A8").values = [["第二张表：人员指标"]];
report.getRange("B10:E13").values = [
  ["区域", "负责人", "人数", "完成率"],
  ["华北一区", "经理甲", 10, 0.9],
  ["华北二区", "经理乙", 8, 0.8],
  ["华东一区", "经理丙", 12, 1.0],
];
report.getRange("D11:D13").format.numberFormat = "0";
report.getRange("E11:E13").format.numberFormat = "0%";

const single = workbook.worksheets.add("单区域数据");
single.getRange("A1:D3").values = [
  ["地区", "经理", "代表", "进量"],
  ["华北一区", "经理甲", "代表甲", 0],
  ["华北一区", "经理甲", "代表乙", 0],
];

const summary = workbook.worksheets.add("汇总说明");
summary.getRange("A1:B5").values = [
  ["使用说明", "值"],
  ["Sheet模式", "保留"],
  ["原始文件", "不会被覆盖"],
  ["处理方式", "复制后删除不匹配行"],
  ["数据隐私", "仅本机处理"],
];
summary.getRange("A7:B10").values = [
  ["验证模块", "用例数"],
  ["规则引擎", 7],
  ["兼容逻辑", 5],
  ["工作簿结构", 5],
];

for (const sheet of workbook.worksheets.items) {
  const used = sheet.getUsedRange();
  if (!used) continue;
  used.format.font = { name: "Microsoft YaHei", size: 10 };
  used.format.verticalAlignment = "center";
  used.format.borders = { preset: "all", style: "thin", color: "#D1D5DB" };
  used.format.autofitColumns();
  used.format.autofitRows();
}

for (const [sheetName, range] of [
  ["对应关系", "A1:B1"],
  ["多行表头销售", "A3:E3"],
  ["单Sheet多表", "A3:D3"],
  ["单Sheet多表", "B10:E10"],
  ["单区域数据", "A1:D1"],
  ["汇总说明", "A1:B1"],
  ["汇总说明", "A7:B7"],
]) {
  workbook.worksheets.getItem(sheetName).getRange(range).format = {
    fill: "#1D4ED8",
    font: { bold: true, color: "#FFFFFF", name: "Microsoft YaHei", size: 10 },
    horizontalAlignment: "center",
  };
}
sales.getRange("A1:E1").format = { fill: "#0F766E", font: { bold: true, color: "#FFFFFF", size: 16 } };
sales.getRange("A2:E2").format = { fill: "#CCFBF1", font: { italic: true, color: "#115E59" } };
report.getRange("A1:E1").format = { fill: "#7C3AED", font: { bold: true, color: "#FFFFFF", size: 15 } };
sales.freezePanes.freezeRows(3);
report.freezePanes.freezeRows(3);

const chart = summary.charts.add("bar", summary.getRange("A7:B10"));
chart.title = "工具特性示例";
chart.hasLegend = false;
chart.setPosition("D2", "J15");

for (const sheet of workbook.worksheets.items) {
  const preview = await workbook.render({ sheetName: sheet.name, autoCrop: "all", scale: 1, format: "png" });
  await fs.writeFile(`${outputDir}/${sheet.name}.png`, new Uint8Array(await preview.arrayBuffer()));
}

const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(`${outputDir}/anonymous_multi_sheet.xlsx`);
console.log(`${outputDir}/anonymous_multi_sheet.xlsx`);
