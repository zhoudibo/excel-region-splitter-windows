import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const path = process.argv[2] || "tests/fixtures/anonymous_multi_sheet.xlsx";
const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(path));
const sheets = await workbook.inspect({ kind: "sheet", include: "id,name", maxChars: 4000 });
const formulas = await workbook.inspect({
  kind: "formula",
  sheetId: "多行表头销售",
  range: "A1:E20",
  maxChars: 4000,
  options: { maxResults: 50 },
});
const styles = await workbook.inspect({
  kind: "computedStyle",
  sheetId: "多行表头销售",
  range: "A1:E9",
  maxChars: 8000,
});
const allText = [sheets.ndjson, formulas.ndjson, styles.ndjson].join("\n");
const errors = allText.match(/#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!)/g) || [];

console.log(JSON.stringify({
  workbook: sheets.ndjson.split("\n").filter(Boolean).map((line) => JSON.parse(line)),
  formulas: formulas.ndjson,
  styleEvidence: styles.ndjson,
  formulaErrors: errors,
}, null, 2));

if (errors.length) process.exitCode = 2;
