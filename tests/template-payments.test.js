import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import ExcelJS from "exceljs";
import { parseTemplatePayment, readTemplatePayments, matchesTemplateCtv } from "../src/lib/template-payments.js";
import { inspectTemplate, exportWorkbook } from "../src/lib/export.js";
import { readSource, reconcile, summarizeCtv } from "../src/lib/reconcile.js";

test("đọc tài khoản HTT ba dòng và có nhãn, giữ số 0, không đoán hai dòng thiếu thông tin", () => {
  const three = parseTemplatePayment("0000123456\r\nNGUYEN VAN A\nMB BANK");
  assert.deepEqual(three, { account: "0000123456", holder: "NGUYEN VAN A", bank: "MB BANK", warnings: [] });
  const labelled = parseTemplatePayment("STK: 0000123456\nChủ tài khoản: NGUYEN VAN A\nNgân hàng: BIDV");
  assert.deepEqual(labelled, { account: "0000123456", holder: "NGUYEN VAN A", bank: "BIDV", warnings: [] });
  const missing = parseTemplatePayment("00001\nVPBank");
  assert.equal(missing.account, "00001");
  assert.equal(missing.holder, "");
  assert.equal(missing.bank, "");
  assert.equal(missing.warnings.length, 1);
  const invalid = parseTemplatePayment("STK: ?\nChủ tài khoản: TEST\nNgân hàng: TEST BANK");
  assert.equal(invalid.account, "");
  assert.equal(invalid.holder, "TEST");
  assert.ok(invalid.warnings.length);
});

test("tài khoản từ mẫu giữ danh tính CTV và nguồn ô; không gán nhầm người cùng tên khác điện thoại", () => {
  const row = (number, label, raw, numeric = false) => ({ number, cells: { B: { text: label }, E: { text: raw, numeric } } });
  const candidates = readTemplatePayments([
    row(3, "CTV A\n0901234567", "00001\nA\nBANK"),
    row(4, "CTV A\n0901234567", "00001\nA\nBANK"),
    row(5, "CTV A\n0901234567", "00002\nA\nBANK"),
    row(6, "CTV B", "123456", true),
    row(7, "CTV C", ""),
  ], "HTT");
  assert.equal(candidates.length, 3);
  assert.equal(candidates[0].id, "HTT!E3");
  assert.equal(candidates[0].phone, "0901234567");
  assert.equal(candidates[1].account, "00002");
  assert.ok(candidates[2].warnings.some((message) => /số 0 đầu/.test(message)));
  assert.equal(matchesTemplateCtv({ name: "CTV A", phone: "0901234567" }, candidates[0]), true);
  assert.equal(matchesTemplateCtv({ name: "CTV A", phone: "0907654321" }, candidates[0]), false);
});

const fixture = await fs.readFile(".private/fixtures/template.xlsx").catch(() => null);
const source = await fs.readFile(".private/fixtures/source.xlsx").catch(() => null);

test("mẫu thật có Quang/VPBank; xuất không tự lấy tài khoản khi chưa chọn; dùng file đã xuất có nhiều CTV làm mẫu mới", { skip: !fixture || !source }, async () => {
  const info = await inspectTemplate(fixture);
  assert.equal(info.templatePayments.length, 1);
  const candidate = info.templatePayments[0];
  assert.equal(candidate.account, "0339708304");
  assert.equal(candidate.holder, "LE VAN QUANG");
  assert.equal(candidate.bank, "VpBank");
  const result = reconcile(await readSource(source), "2026-10-21", "2026-11-20");
  assert.equal(matchesTemplateCtv(result.groups[0], candidate), true);
  const payments = Object.fromEntries(result.groups.map((group, i) => [group.key, {
    account: `0000${i}12345`, holder: `TEST HOLDER ${i}`, bank: `TEST BANK ${i}`,
  }]));
  const output = await exportWorkbook(fixture, result, payments, "2026-11-28");
  const reusable = await inspectTemplate(output);
  assert.equal(reusable.templatePayments.length, 3);
  assert.deepEqual(reusable.templatePayments.map((p) => p.account), ["0000012345", "0000112345", "0000212345"]);
  const subset = summarizeCtv(result.included.slice(-1), result.start, result.end);
  const again = await exportWorkbook(output, subset, payments, "2026-11-28");
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(again);
  assert.equal(wb.getWorksheet("HTT").getCell("E3").value, "0000212345\nTEST HOLDER 2\nTEST BANK 2");
  assert.equal(wb.getWorksheet("HTT").getCell("C4").result, 960000);
  assert.equal(wb.getWorksheet("HTT").getCell("B5").value, null);
  assert.equal(wb.getWorksheet("dntt moi ").getCell("D17").result, 960000);
  assert.equal((await inspectTemplate(again)).templatePayments.length, 1);
});

test("xuất dòng CTV tự loại do ngày/tỷ lệ lỗi giữ dữ liệu gốc và lý do thay vì crash hoặc tự loại lại", { skip: !fixture || !source }, async () => {
  const base = reconcile(await readSource(source), "2026-10-21", "2026-11-20");
  const row = { ...base.included[0], paidAt: null, rawDate: "ngày cần kiểm tra", rate: null, rawRate: "chưa rõ", reasons: ["Ngày thanh toán không hợp lệ", "Hoa hồng không hợp lệ"] };
  const chosen = summarizeCtv([row], base.start, base.end);
  const output = await exportWorkbook(fixture, chosen, {}, "2026-11-28");
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(output);
  const s = wb.getWorksheet("Tổng_Hợp");
  assert.equal(s.getCell("P4").value, "ngày cần kiểm tra");
  assert.equal(s.getCell("M4").value, "chưa rõ");
  assert.equal(s.getCell("Q4").value, "Chọn thủ công: Ngày thanh toán không hợp lệ; Hoa hồng không hợp lệ");
  assert.equal(s.getCell("N5").result, row.amount);
  assert.equal(wb.getWorksheet("HTT").getCell("E3").value, null);
});
