import fs from "node:fs/promises";
import { Workbook, SpreadsheetFile } from "@oai/artifact-tool";

if (process.argv.length !== 4) {
  throw new Error("用法：node build_subsidy_comparison_report.mjs 数据.json 输出.xlsx");
}

const dataPath = process.argv[2];
const outputPath = process.argv[3];
const data = JSON.parse(await fs.readFile(dataPath, "utf8"));
const workbook = Workbook.create();
const headers = [
  "销量层级",
  "净利率类型",
  "竞对/市场第一销量",
  "我方销量",
  "销量差值",
  "竞对/市场第一交易额",
  "我方交易额",
  "交易额差值",
  "竞对/市场第一补贴率",
  "我方历史补贴率",
  "补贴率差值",
  "我方新补贴率",
  "竞对/市场第一净利率",
  "我方历史补贴净利率",
  "我方新补贴净利率",
  "竞对/市场第一净利润",
  "我方历史净利润",
  "我方新补贴净利润",
];

let tableIndex = 0;
for (const [sheetName, rows] of Object.entries(data.sheets)) {
  tableIndex += 1;
  if (!Array.isArray(rows) || rows.length !== 21) {
    throw new Error(`${sheetName} 期望21行，实际${rows?.length ?? 0}行`);
  }
  const sheet = workbook.worksheets.add(sheetName.slice(0, 31));
  sheet.getRange("A1:R1").values = [headers];
  sheet.getRange("A2:R22").values = rows.map((row) => [
    row.capacity,
    row.margin,
    row.competitor_sales,
    row.own_sales,
    null,
    row.competitor_trade,
    row.own_trade,
    null,
    row.competitor_rate,
    row.own_old_rate,
    null,
    row.own_new_rate,
    row.competitor_net_margin,
    row.own_old_net_margin,
    row.own_new_net_margin,
    row.competitor_net_profit,
    row.own_old_net_profit,
    row.own_new_net_profit,
  ]);
  sheet.getRange("E2").formulas = [["=C2-D2"]];
  sheet.getRange("E2:E22").fillDown();
  sheet.getRange("H2").formulas = [["=F2-G2"]];
  sheet.getRange("H2:H22").fillDown();
  sheet.getRange("K2").formulas = [["=I2-J2"]];
  sheet.getRange("K2:K22").fillDown();

  const header = sheet.getRange("A1:R1");
  header.format.fill = "#008D76";
  header.format.font = { color: "#FFFFFF", bold: true, size: 11 };
  header.format.horizontalAlignment = "center";
  header.format.verticalAlignment = "center";
  header.format.rowHeight = 42;
  sheet.getRange("A2:R22").format.wrapText = true;
  sheet.getRange("A2:R22").format.verticalAlignment = "center";
  sheet.getRange("A2:B22").format.horizontalAlignment = "center";
  sheet.getRange("C2:H22").format.numberFormat = "#,##0.00";
  sheet.getRange("I2:O22").format.numberFormat = "0.00%";
  sheet.getRange("P2:R22").format.numberFormat = "#,##0.00";
  sheet.getRange("A2:B22").format.columnWidth = 17;
  sheet.getRange("C2:H22").format.columnWidth = 16;
  sheet.getRange("I2:O22").format.columnWidth = 19;
  sheet.getRange("P2:R22").format.columnWidth = 19;
  sheet.getRange("A22:R22").format.fill = "#FFF2CC";
  sheet.getRange("A22:R22").format.font = { bold: true, color: "#4D3A00" };
  for (let row = 2; row <= 22; row += 2) {
    sheet.getRange(`A${row}:R${row}`).format.fill = "#E8F6F2";
  }
  sheet.freezePanes.freezeRows(1);
  sheet.getRange("A1:R22").format.autofitRows();
  sheet.tables.add("A1:R22", true, `ComparisonTable${tableIndex}`);
}

for (const sheetName of Object.keys(data.sheets)) {
  const inspected = await workbook.inspect({
    kind: "table",
    sheetId: sheetName.slice(0, 31),
    range: "A1:R22",
    include: "values,formulas",
    tableMaxRows: 22,
    tableMaxCols: 18,
    maxChars: 14000,
  });
  console.log(`---${sheetName}---`);
  console.log(inspected.ndjson);
  const preview = await workbook.render({
    sheetName: sheetName.slice(0, 31),
    range: "A1:R22",
    scale: 1.05,
    format: "png",
  });
  await fs.writeFile(
    `${outputPath}.${sheetName}.png`,
    new Uint8Array(await preview.arrayBuffer()),
  );
}

const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 100 },
  summary: "final formula error scan",
});
console.log("---formula-errors---");
console.log(errors.ndjson);

await fs.mkdir(outputPath.slice(0, outputPath.lastIndexOf("/")), { recursive: true });
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(outputPath);
console.log(outputPath);
