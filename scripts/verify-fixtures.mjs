import fs from "node:fs/promises";
import assert from "node:assert/strict";
import { readSource, reconcile } from "../src/lib/reconcile.js";
import {
  inspectTemplate,
  exportWorkbook,
  exportFilename,
} from "../src/lib/export.js";
import { openWorkbook, rowsOf, all, first, xml } from "../src/lib/ooxml.js";
const template = await fs.readFile(".private/fixtures/template.xlsx");
const source = await readSource(
  await fs.readFile(".private/fixtures/source.xlsx"),
);
const result = reconcile(source, "2026-10-21", "2026-11-20");
assert.equal(result.included.length, 8);
assert.equal(result.groups.length, 3);
assert.equal(result.total, 4974000);
assert.deepEqual(
  result.groups.map((g) => [g.name, g.records.length, g.total]),
  [
    ["Anh Quang Hoè Thị", 6, 2214000],
    ["Chị Vân CTV", 1, 1800000],
    ["Chị Oanh CTV", 1, 960000],
  ],
);
const expected = new Map([
  ["111126HKDSDS-HZHB/2026", 570000],
  ["291026SDS-YL1UW/2026", 480000],
  ["281026HKDSDS-HWSA/2026", 1800000],
  ["281026SDS-MKE9A/2026", 288000],
  ["281026SDS-VNQFS/2026", 288000],
  ["271026SDS-HCUAW/2026", 960000],
  ["211026SDS-SWTTQ/2026", 288000],
  ["141126SDS-VBN8R/2026", 300000],
]);
for (const r of result.included)
  assert.equal(r.amount, expected.get(r.contract), r.contract);
const info = await inspectTemplate(template);
const bytes = await exportWorkbook(template, result, {}, "2026-11-21");
await fs.mkdir(".private/outputs", { recursive: true });
const filename = exportFilename(result.start, result.end);
await fs.writeFile(`.private/outputs/${filename}`, bytes);
const before = await openWorkbook(template),
  after = await openWorkbook(bytes);
for (const f of Object.keys(before.zip.files)) {
  if (
    [
      "xl/worksheets/sheet3.xml",
      "xl/worksheets/sheet4.xml",
      "xl/worksheets/sheet5.xml",
      "xl/styles.xml",
      "xl/workbook.xml",
      "xl/_rels/workbook.xml.rels",
      "[Content_Types].xml",
      "xl/calcChain.xml",
    ].includes(f)
  )
    continue;
  assert.deepEqual(
    await after.zip.file(f).async("uint8array"),
    await before.zip.file(f).async("uint8array"),
    `Unexpected change ${f}`,
  );
}
for (const name of info.updated) {
  const sheet = after.sheets.find((s) => s.name === name),
    old = before.sheets.find((s) => s.name === name);
  const doc = await after.read(sheet.path),
    original = await before.read(old.path);
  for (const tag of ["cols", "pageMargins", "pageSetup", "sheetPr"])
    assert.equal(
      first(doc, tag) ? xml(first(doc, tag)) : "",
      first(original, tag) ? xml(first(original, tag)) : "",
      `${name}: ${tag}`,
    );
  for (const f of all(doc, "f")) assert.ok(!/#REF!/.test(f.textContent));
}
const summary = rowsOf(await after.read("xl/worksheets/sheet3.xml"), after);
const details = summary.filter((r) => r.number >= 4 && r.number <= 11);
assert.equal(details.length, 8);
for (const [i, r] of details.entries()) {
  const src = result.included[i];
  assert.equal(r.cells.E.text, src.contract);
  assert.equal(r.cells.D.text, src.tax);
  assert.equal(r.cells.D.type, "inlineStr");
  assert.equal(r.cells.N.value, src.amount);
  assert.equal(r.cells.R.value, src.amount);
  assert.equal(r.cells.C.text, src.customer);
  assert.equal(r.cells.P.numeric, true);
  assert.equal(r.cells.P.format, "dd/mm/yyyy");
  assert.equal(
    r.cells.L.value,
    src.actual - (src.integration ?? 0) - (src.design ?? 0),
  );
  assert.equal(
    r.cells.L.formula,
    `H${r.number}-SUM(I${r.number},J${r.number},K${r.number})`,
  );
}
assert.equal(summary.find((r) => r.number === 12).cells.N.value, 4974000);
assert.equal(summary.find((r) => r.number === 12).cells.L.value, 16580000);
const requests = rowsOf(await after.read("xl/worksheets/sheet5.xml"), after);
assert.equal(requests.find((r) => r.number === 11).cells.B.value, 4974000);
assert.equal(
  requests.find((r) => r.number === 12).cells.B.value,
  "Bốn triệu chín trăm bảy mươi bốn nghìn đồng",
);
assert.equal(
  requests.find((r) => r.number === 17).cells.C.text,
  "TT hoa hồng CTV kỳ 21/10/2026–20/11/2026",
);
assert.equal(requests.find((r) => r.number === 17).cells.D.value, 4974000);
assert.equal(requests.find((r) => r.number === 17).cells.D.formula, "'HTT'!C6");
assert.equal(requests.find((r) => r.number === 18).cells.A.text, "Tổng cộng");
assert.equal(requests.find((r) => r.number === 18).cells.D.value, 4974000);
const h = rowsOf(await after.read("xl/worksheets/sheet4.xml"), after);
for (const r of h.filter((r) => r.number >= 3 && r.number <= 5))
  assert.equal(r.cells.E.value, "");
console.log(
  JSON.stringify(
    {
      counts: {
        included: result.included.length,
        excluded: result.excluded.length,
        ctv: result.groups.length,
      },
      total: result.total,
      groups: result.groups.map((g) => ({
        name: g.name,
        count: g.records.length,
        total: g.total,
      })),
      warnings: result.included.flatMap((r) =>
        r.warnings.map((w) => `Dòng ${r.sourceRow}: ${w}`),
      ),
      output: `.private/outputs/${filename}`,
      status:
        "PASS: each contract, identifiers, totals, formulas, widths, print setup, and unchanged parts",
    },
    null,
    2,
  ),
);
