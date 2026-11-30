import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import ExcelJS from "exceljs";
import { openWorkbook, rowsOf, all, first, xml } from "../src/lib/ooxml.js";
import { inspectTemplate, exportWorkbook } from "../src/lib/export.js";
import { inspectProactiveTemplate, exportProactiveWorkbook } from "../src/lib/proactive-export.js";
import { readSource, reconcile } from "../src/lib/reconcile.js";
import { readProactiveSource, reconcileProactive, compareProactiveTemplate } from "../src/lib/proactive.js";
import { DEFAULT_REQUEST_RECIPIENT } from "../src/lib/document-info.js";

const ctv = await fs.readFile("public/templates/Mau_bien_ban_doi_soat_CTV.xlsx");
const pro = await fs.readFile("public/templates/Mau_bien_ban_doi_soat_Chu_dong.xlsx");
const source = await fs.readFile(".private/fixtures/source.xlsx").catch(() => null);
const proactiveSource = await fs.readFile(".private/fixtures/proactive-source.xlsx").catch(() => null);

test("mẫu tải công khai chỉ có biểu mẫu trống, không có dữ liệu cũ trong ô, sheet ẩn, shared strings hoặc metadata", async () => {
  const ctvInfo = await inspectTemplate(ctv), proInfo = await inspectProactiveTemplate(pro);
  assert.equal(ctvInfo.sheets.length, 3);
  assert.ok(ctvInfo.sheets.every((sheet) => !sheet.hidden));
  assert.deepEqual(ctvInfo.templatePayments, []);
  assert.equal(ctvInfo.totalRow, 11);
  assert.ok(proInfo.records.every((row) => !row.contract && !row.customer && row.amount === null));
  assert.equal(proInfo.total, 0);
  assert.equal(proInfo.rawAccount, "");
  for (const bytes of [ctv, pro]) {
    const wb = await openWorkbook(bytes);
    const paths = Object.keys(wb.zip.files);
    assert.ok(!paths.some((name) => /sharedStrings|comments|persons|docProps|externalLinks|calcChain|sheet\d+\.xml\.rels/i.test(name)));
    const documents = [];
    for (const name of paths.filter((name) => /\.xml$/.test(name))) documents.push(await wb.zip.file(name).async("string"));
    assert.doesNotMatch(documents.join("\n"), /Chu Anh Dũng|0339708304|LE VAN QUANG|VpBank|HOANG THI NHAT LE|2300131082003|NHA KHOA HOÀNG LINH|KHÁNH NAM|\/Users\//iu);
    const excel = new ExcelJS.Workbook(); await excel.xlsx.load(bytes);
    assert.equal(excel.worksheets.length, bytes === ctv ? 3 : 2);
    const request = excel.getWorksheet(bytes === ctv ? "dntt moi " : "DNTT - Chủ động");
    assert.equal(request.getCell(bytes === ctv ? "A7" : "A5").value, DEFAULT_REQUEST_RECIPIENT);
  }
  const wb = await openWorkbook(ctv);
  const summary = rowsOf(await wb.read(wb.sheets[0].path), wb);
  for (const row of summary.filter((row) => row.number >= 4 && row.number < 11))
    for (const col of ["A","B","C","D","E","F","G","H","I","J","K","M","N","O","P","Q"])
      assert.equal(row.cells[col]?.text || "", "");
});

test("mẫu trống giữ nguyên cột, ô gộp, lề và thiết lập in của file tham chiếu", async (t) => {
  const reference = await fs.readFile(".private/fixtures/template-blank-reference.xlsx").catch(() => null);
  if (!reference) return t.skip("Không có file tham chiếu riêng tư");
  const original = await openWorkbook(reference), blank = await openWorkbook(ctv);
  for (const sheet of blank.sheets) {
    const before = await original.read(original.sheets.find((item) => item.name === sheet.name).path);
    const after = await blank.read(sheet.path);
    for (const tag of ["cols", "mergeCells", "pageMargins"])
      assert.equal(xml(first(after, tag)), xml(first(before, tag)), `${sheet.name}: ${tag}`);
    // Public blank forms keep page settings, but do not bind to the original
    // author's machine-specific printer driver.
    const settings = (doc) => Object.fromEntries(Array.from(first(doc, "pageSetup").attributes)
      .filter((attr) => attr.name !== "r:id" && !attr.name.startsWith("xmlns"))
      .map((attr) => [attr.name, attr.value]));
    assert.deepEqual(settings(after), settings(before), `${sheet.name}: pageSetup`);
  }
  assert.equal(all(blank.book, "definedName").filter((node) => node.getAttribute("name") === "_xlnm.Print_Area").length, 3);
});

test("mẫu trống CTV dùng xuất được 8 hợp đồng/3 CTV/4.974.000đ, không điền tài khoản hay nhân sự cũ", { skip: !source }, async () => {
  const result = reconcile(await readSource(source), "2026-10-21", "2026-11-20");
  const bytes = await exportWorkbook(ctv, result, {}, "2026-11-30");
  const wb = new ExcelJS.Workbook(); await wb.xlsx.load(bytes);
  assert.equal(wb.getWorksheet("Tổng_Hợp").getCell("N12").result, 4974000);
  assert.equal(wb.getWorksheet("HTT").getCell("C6").result, 4974000);
  assert.equal(wb.getWorksheet("HTT").getCell("E3").value, null);
  assert.equal(wb.getWorksheet("dntt moi ").getCell("B8").value, null);
  assert.equal(wb.getWorksheet("dntt moi ").getCell("D17").result, 4974000);
  assert.equal(wb.getWorksheet("dntt moi ").getCell("A7").value, DEFAULT_REQUEST_RECIPIENT);
});

test("mẫu trống chủ động không tạo chênh lệch với dữ liệu lịch sử; xuất đúng 4 hợp đồng/3.429.000đ", { skip: !proactiveSource }, async () => {
  const result = reconcileProactive(await readProactiveSource(proactiveSource), "2026-10-21", "2026-11-20");
  assert.equal(compareProactiveTemplate(result, await inspectProactiveTemplate(pro)), null);
  const bytes = await exportProactiveWorkbook(pro, result, {}, "2026-11-30");
  const wb = new ExcelJS.Workbook(); await wb.xlsx.load(bytes);
  assert.equal(wb.getWorksheet("Chi tiết - Chủ động").getCell("J7").result, 3429000);
  assert.equal(wb.getWorksheet("DNTT - Chủ động").getCell("D16").result, 3429000);
  assert.equal(wb.getWorksheet("DNTT - Chủ động").getCell("A13").value, null);
  assert.equal(wb.getWorksheet("DNTT - Chủ động").getCell("A5").value, DEFAULT_REQUEST_RECIPIENT);
});
