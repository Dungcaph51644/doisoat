import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import ExcelJS from "exceljs";
import { DEFAULT_DOCUMENT_INFO, DEFAULT_REQUEST_RECIPIENT, validateDocumentInfo } from "../src/lib/document-info.js";
import { exportWorkbook } from "../src/lib/export.js";
import { exportProactiveWorkbook } from "../src/lib/proactive-export.js";
import { readSource, reconcile } from "../src/lib/reconcile.js";
import { readProactiveSource, reconcileProactive } from "../src/lib/proactive.js";

const profile = { ...DEFAULT_DOCUMENT_INFO, staffName: "  Nguyễn Văn An  ", accountantName: "Lê Minh Hà" };
const fixtures = await Promise.all(["source", "proactive-source"].map((name) =>
  fs.readFile(`.private/fixtures/${name}.xlsx`).catch(() => null)));

test("thiếu tên nhân viên, kế toán phụ trách hoặc bộ phận không được xuất; tên được giữ là văn bản", async () => {
  assert.throws(() => validateDocumentInfo(DEFAULT_DOCUMENT_INFO), /tên nhân viên/);
  assert.throws(() => validateDocumentInfo({ staffName: "An", department: " " }), /bộ phận/);
  assert.throws(() => validateDocumentInfo({ staffName: "An", department: "Kinh doanh" }), /kế toán phụ trách/);
  assert.equal(validateDocumentInfo(profile).staffName, "Nguyễn Văn An");
  assert.throws(() => validateDocumentInfo({ ...profile, staffName: "A".repeat(101) }), /100 ký tự/);
  if (fixtures[0]) {
    const result = reconcile(await readSource(fixtures[0]), "2026-10-21", "2026-11-20");
    await assert.rejects(exportWorkbook(null, result, {}, "2026-11-30", {}), /tên nhân viên/);
  }
  if (fixtures[1]) {
    const result = reconcileProactive(await readProactiveSource(fixtures[1]), "2026-10-21", "2026-11-20");
    await assert.rejects(exportProactiveWorkbook(null, result, {}, "2026-11-30", { staffName: "An", department: "" }), /bộ phận/);
  }
});

test("CTV: điền NVKD, bộ phận, sáu người ký đúng vai trò trong mẫu trống và mẫu cũ", { skip: !fixtures[0] }, async () => {
  const result = reconcile(await readSource(fixtures[0]), "2026-10-21", "2026-11-20");
  for (const path of ["public/templates/Mau_bien_ban_doi_soat_CTV.xlsx", ".private/fixtures/template.xlsx"]) {
    const wb = new ExcelJS.Workbook();
    const template = await fs.readFile(path);
    await wb.xlsx.load(await exportWorkbook(template, result, {}, "2026-11-30", profile));
    const request = wb.getWorksheet("dntt moi ");
    assert.equal(request.getCell("A7").value, DEFAULT_REQUEST_RECIPIENT);
    assert.equal(wb.getWorksheet("Tổng_Hợp").getCell("C2").value, "Nguyễn Văn An");
    assert.equal(request.getCell("A2").value, "Bộ phận: Phòng kinh doanh");
    assert.equal(request.getCell("B8").value, "Nguyễn Văn An");
    assert.equal(request.getCell("B9").value, "Phòng kinh doanh");
    assert.equal(request.getCell("D28").formula, "B8");
    assert.equal(request.getCell("D28").result, "Nguyễn Văn An");
    assert.equal(request.getCell("D17").result, 4974000);
    assert.ok(request.model.merges.includes("A40:B40"));
    assert.equal(request.getCell("A40").alignment.horizontal, "center");
    for (const [cell, key] of Object.entries({ A28: "directorName", C28: "salesManagerName", A40: "accountantName", C40: "chiefAccountantName", D40: "paymentAccountantName" }))
      assert.equal(request.getCell(cell).value, profile[key]);
  }
});

test("chủ động: thay tên cũ ở toàn bộ vị trí, mặc định và tên kế toán phụ trách ghi đúng ô", { skip: !fixtures[1] }, async () => {
  const result = reconcileProactive(await readProactiveSource(fixtures[1]), "2026-10-21", "2026-11-20");
  for (const path of ["public/templates/Mau_bien_ban_doi_soat_Chu_dong.xlsx", ".private/fixtures/proactive-template.xlsx"]) {
    const wb = new ExcelJS.Workbook();
    const template = await fs.readFile(path);
    await wb.xlsx.load(await exportProactiveWorkbook(template, result, {}, "2026-11-30", profile));
    const request = wb.getWorksheet("DNTT - Chủ động");
    assert.equal(request.getCell("A5").value, DEFAULT_REQUEST_RECIPIENT);
    assert.equal(wb.getWorksheet("Chi tiết - Chủ động").getCell("B1").value, "NVKD: Nguyễn Văn An");
    assert.equal(request.getCell("A2").value, "Bộ phận: Phòng kinh doanh");
    assert.equal(request.getCell("B6").value, "Nguyễn Văn An");
    assert.equal(request.getCell("B7").value, "Phòng kinh doanh");
    assert.equal(request.getCell("D27").formula, "B6");
    assert.equal(request.getCell("D27").result, "Nguyễn Văn An");
    assert.equal(request.getCell("D16").result, 3429000);
    for (const [cell, key] of Object.entries({ A27: "directorName", C27: "salesManagerName", A40: "accountantName", C40: "chiefAccountantName", D40: "paymentAccountantName" }))
      assert.equal(request.getCell(cell).value, profile[key]);
  }
});
