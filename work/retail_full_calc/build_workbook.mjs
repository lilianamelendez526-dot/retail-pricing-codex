import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const scriptDir = path.dirname(fileURLToPath(import.meta.url));
const projectRoot = path.resolve(scriptDir, "../..");
const workDir = process.argv[2] || scriptDir;
const outputDir = process.argv[3] || path.join(projectRoot, "outputs", "retail_full_calc");
const outputName = process.argv[4] || "门店基准值0706-活动价测算结果.xlsx";
const dataPath = path.join(workDir, "retail_calc_data.json");
const outputPath = path.join(outputDir, outputName);

const payload = JSON.parse(await fs.readFile(dataPath, "utf8"));

function colName(index) {
  let n = index + 1;
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - m) / 26);
  }
  return s;
}

function normalizeMatrix(rows) {
  return rows.map((row) => row.map((value) => value === undefined ? null : value));
}

function isRateHeader(header) {
  if (/竞对锚定品售价\/我方锚定品售价|竞对售价\/我方售价/.test(header)) {
    return true;
  }
  return /率|倍数|价格系数|底线值/.test(header) && !/价格|活动价|售价|进价|金额|利润|交易额|费用/.test(header);
}

function isMoneyHeader(header) {
  return /售价|进价|活动价|交易额|补贴额|费用|利润|价格|底线价|上限价/.test(header) && !/率/.test(header);
}

function isCountHeader(header) {
  return /SKU数|数量|销量|订单量|行数|非空数量/.test(header);
}

async function writeSheet(workbook, sheetName, headers, rows, tableName) {
  const sheet = workbook.worksheets.add(sheetName);
  sheet.showGridLines = false;
  const allRows = [headers, ...normalizeMatrix(rows)];
  const rowCount = allRows.length;
  const colCount = headers.length;
  const lastCol = colName(colCount - 1);

  sheet.getRangeByIndexes(0, 0, 1, colCount).values = [headers];
  const chunkSize = 800;
  for (let start = 1; start < rowCount; start += chunkSize) {
    const chunk = allRows.slice(start, Math.min(start + chunkSize, rowCount));
    sheet.getRangeByIndexes(start, 0, chunk.length, colCount).values = chunk;
  }

  const used = sheet.getRange(`A1:${lastCol}${rowCount}`);
  const headerRange = sheet.getRange(`A1:${lastCol}1`);
  headerRange.format = {
    fill: "#155E75",
    font: { bold: true, color: "#FFFFFF" },
  };
  headerRange.format.wrapText = true;
  headerRange.format.rowHeight = 32;
  used.format.borders = { preset: "all", style: "thin", color: "#E5E7EB" };
  sheet.freezePanes.freezeRows(1);

  for (let i = 0; i < colCount; i += 1) {
    const header = headers[i];
    const col = colName(i);
    const range = sheet.getRange(`${col}2:${col}${rowCount}`);
    if (isRateHeader(header)) {
      range.format.numberFormat = "0.00%";
    } else if (isMoneyHeader(header)) {
      range.format.numberFormat = "#,##0.00";
    } else if (isCountHeader(header)) {
      range.format.numberFormat = "#,##0";
    }
  }

  const narrow = new Set(["商品编码", "规格", "城市", "店型", "调价结果", "计算状态", "门店一级标签", "门店二级标签"]);
  for (let i = 0; i < colCount; i += 1) {
    const header = headers[i];
    const col = colName(i);
    const colRange = sheet.getRange(`${col}:${col}`);
    if (header === "全流程判断逻辑" || header === "规则说明" || header === "说明" || header === "计算说明") {
      colRange.format.columnWidth = 48;
      colRange.format.wrapText = true;
    } else if (narrow.has(header)) {
      colRange.format.columnWidth = 14;
    } else if (/名称|商品|判断规则|业务含义/.test(header)) {
      colRange.format.columnWidth = 28;
      colRange.format.wrapText = true;
    } else {
      colRange.format.columnWidth = 16;
    }
  }

  if (rowCount > 1 && rowCount * colCount < 900000) {
    try {
      const table = sheet.tables.add(`A1:${lastCol}${rowCount}`, true, tableName);
      table.showFilterButton = true;
    } catch (error) {
      console.log(`skip table ${sheetName}: ${error.message}`);
    }
  }

  return sheet;
}

const workbook = Workbook.create();
const sheetEntries = Object.entries(payload.sheets);
let tableIndex = 1;
for (const [sheetName, [headers, rows]] of sheetEntries) {
  await writeSheet(workbook, sheetName, headers, rows, `T${tableIndex}`);
  tableIndex += 1;
}

const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 100 },
  summary: "final formula error scan",
});
console.log(errors.ndjson);

const inspect = await workbook.inspect({
  kind: "table",
  range: "数据质检!A1:B20",
  include: "values",
  tableMaxRows: 20,
  tableMaxCols: 4,
  maxChars: 6000,
});
console.log(inspect.ndjson);

const previews = [];
for (const [sheetName] of sheetEntries) {
  const blob = await workbook.render({ sheetName, range: "A1:H20", scale: 1, format: "png" });
  const bytes = new Uint8Array(await blob.arrayBuffer());
  const safeName = sheetName.replace(/[\\/:*?"<>|]/g, "_");
  const previewPath = path.join(workDir, `${safeName}.png`);
  await fs.writeFile(previewPath, bytes);
  previews.push(previewPath);
}
console.log(JSON.stringify({ previews: previews.length, meta: payload.meta }, null, 2));

await fs.mkdir(outputDir, { recursive: true });
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(outputPath);
console.log(JSON.stringify({ outputPath }, null, 2));
