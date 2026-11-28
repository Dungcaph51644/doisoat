import fs from "node:fs/promises";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";
import {
  readProactiveSource,
  reconcileProactive,
  compareProactiveTemplate,
  proactiveFilename,
} from "../src/lib/proactive.js";
import {
  inspectProactiveTemplate,
  exportProactiveWorkbook,
} from "../src/lib/proactive-export.js";
import { openWorkbook, first, xml } from "../src/lib/ooxml.js";
const input = await fs.readFile(".private/fixtures/proactive-source.xlsx");
const template = await fs.readFile(".private/fixtures/proactive-template.xlsx");
const source = await readProactiveSource(input),
  info = await inspectProactiveTemplate(template);
const result = reconcileProactive(source, "2026-10-21", "2026-11-20");
assert.equal(source.records.length, 5);
assert.equal(result.included.length, 4);
assert.equal(result.excluded.length, 1);
assert.equal(result.actualTotal, 22860000);
assert.equal(result.revenueTotal, 22860000);
assert.equal(result.total, 3429000);
assert.equal(result.invalidRows.length, 0);
const expected = new Map([
  ["021126SDS-VNP9O/2026", [13500000, 2025000, "0500555698"]],
  ["041126SDS-HNMJ2/2026", [460000, 69000, "0107719936"]],
  ["021126SDS-TP7AK/2026", [5700000, 855000, "3702269952"]],
  ["201026SDS-KNSST/2026", [3200000, 480000, "5702088893"]],
]);
for (const r of result.included)
  assert.deepEqual([r.revenue, r.amount, r.tax], expected.get(r.contract));
assert.equal(result.excluded[0].contract, "041126SDS-THBNK/2026");
assert.equal(info.total, 3540000);
const difference = compareProactiveTemplate(result, info);
assert.equal(difference.onlyInTemplate[0].contract, "161126SDS-VBWJP/2026");
assert.equal(difference.onlyInSource[0].contract, "041126SDS-HNMJ2/2026");
assert.equal(difference.difference, -111000);
const output = await exportProactiveWorkbook(
  template,
  result,
  {},
  "2026-11-28",
);
await fs.mkdir(".private/outputs", { recursive: true });
const filename = proactiveFilename(result.start, result.end);
await fs.writeFile(`.private/outputs/${filename}`, output);
const independent = new ExcelJS.Workbook();
await independent.xlsx.load(output);
const detail = independent.getWorksheet("Chi tiết - Chủ động"),
  request = independent.getWorksheet("DNTT - Chủ động");
assert.equal(independent.worksheets.length, 2);
for (const [i, r] of result.included.entries()) {
  const rn = i + 3;
  assert.equal(detail.getCell(`C${rn}`).value, r.customer);
  assert.equal(detail.getCell(`D${rn}`).value, r.tax);
  assert.equal(detail.getCell(`E${rn}`).value, r.contract);
  assert.equal(detail.getCell(`J${rn}`).value, r.amount);
  assert.equal(detail.getCell(`H${rn}`).result, r.revenue);
}
assert.equal(detail.getCell("J7").result, 3429000);
assert.equal(detail.getCell("G7").result, 22860000);
assert.equal(detail.getCell("H7").result, 22860000);
assert.equal(detail.getCell("L3").value, null);
assert.equal(detail.getCell("L6").master.address, "L3");
assert.equal(request.getCell("B9").result, 3429000);
assert.equal(
  request.getCell("B10").value,
  "Ba triệu bốn trăm hai mươi chín nghìn đồng",
);
assert.equal(
  request.getCell("C15").result,
  "TT hoa hồng chủ động kỳ 21/10/2026–20/11/2026",
);
assert.equal(request.getCell("D15").result, 3429000);
assert.equal(request.getCell("D16").result, 3429000);
assert.equal(request.getCell("B29").result, 3429000);
assert.equal(request.getCell("B30").result, request.getCell("B10").value);
assert.equal(request.getCell("D27").result, "Chu Anh Dũng");
const before = await openWorkbook(template),
  after = await openWorkbook(output);
const changed = new Set([
  "xl/worksheets/sheet1.xml",
  "xl/worksheets/sheet2.xml",
  "xl/workbook.xml",
  "xl/styles.xml",
  "xl/calcChain.xml",
  "xl/_rels/workbook.xml.rels",
  "[Content_Types].xml",
]);
for (const path of Object.keys(before.zip.files))
  if (!changed.has(path) && !before.zip.files[path].dir)
    assert.deepEqual(
      await after.zip.file(path).async("uint8array"),
      await before.zip.file(path).async("uint8array"),
      path,
    );
for (const sheet of before.sheets) {
  const old = await before.read(sheet.path),
    updated = await after.read(sheet.path);
  for (const tag of ["cols", "pageMargins", "pageSetup", "sheetPr"])
    assert.equal(
      first(updated, tag) ? xml(first(updated, tag)) : "",
      first(old, tag) ? xml(first(old, tag)) : "",
      `${sheet.name} ${tag}`,
    );
}
console.log(
  JSON.stringify(
    {
      status: "PASS",
      sourceRecords: source.records.length,
      included: result.included.length,
      excluded: result.excluded.length,
      revenue: result.revenueTotal,
      commission: result.total,
      oldTemplateCommission: info.total,
      difference: difference.difference,
      output: `.private/outputs/${filename}`,
      contracts: result.included.map((r) => ({
        contract: r.contract,
        amount: r.amount,
      })),
    },
    null,
    2,
  ),
);
