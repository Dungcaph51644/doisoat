import test from "node:test";
import assert from "node:assert/strict";
import { readReconciliationDraft, draftScope } from "../src/lib/drafts.js";
import { filterExcluded, EMPTY_EXCLUDED_FILTERS } from "../src/lib/excluded-filters.js";
import { contractRowId } from "../src/lib/selection.js";

const file = { name: "Nguồn.xlsx", bytes: new Uint8Array([1, 2, 3]) };
const period = { start: "2026-10-21", end: "2026-11-20" };
const row = (sourceRow, extra = {}) => ({ sourceRow, sourceSheet: "Nguồn", ctv: "Chị Huyền\n0919733647",
  customer: "Công ty Đặng Hà", tax: "0012345678", contract: "0001/HĐ", rawRate: "40%", reasons: ["Hoa hồng 40% — nguồn thuế"], ...extra });

test("bản nháp giữ file gốc, mẫu, ngày và lựa chọn độc lập theo kỳ/dòng; không lưu tổng tính sẵn", () => {
  const scope = draftScope(period), other = draftScope({ ...period, end: "2026-11-19" });
  const id1 = contractRowId(row(2)), id2 = contractRowId(row(3));
  const record = { version: 1, savedAt: "2026-12-01T00:00:00Z", data: {
    kind: "ctv", sourceFile: file, template: file, period, requestDate: "2026-11-30",
    choices: { [scope]: [id1, id2], [other]: [], invalid: [null, 42] }, view: { tab: "excluded" },
  }};
  const restored = readReconciliationDraft(structuredClone(record), "ctv");
  assert.deepEqual(restored.sourceFile.bytes, file.bytes);
  assert.deepEqual(restored.choices[scope], [id1, id2]);
  assert.deepEqual(restored.choices[other], []);
  assert.deepEqual(restored.choices.invalid, []);
  assert.equal(restored.requestDate, "2026-11-30");
  assert.equal(restored.total, undefined);
  assert.equal(restored.view.tab, "excluded");
});

test("không phục hồi nhầm mục, file thiếu, bản nháp hỏng hoặc phiên bản khác", () => {
  assert.equal(readReconciliationDraft(undefined, "ctv"), null);
  const data = { kind: "proactive", sourceFile: file, template: null, period, requestDate: "2026-11-30" };
  assert.ok(readReconciliationDraft({ version: 1, data }, "proactive"));
  assert.throws(() => readReconciliationDraft({ version: 1, data }, "ctv"), /không hợp lệ/);
  assert.throws(() => readReconciliationDraft({ version: 2, data }, "proactive"), /không hợp lệ/);
  assert.throws(() => readReconciliationDraft({ version: 1, data: { ...data, sourceFile: { ...file, bytes: "abc" } } }, "proactive"), /không hợp lệ/);
  assert.throws(() => readReconciliationDraft({ version: 1, data: { ...data, template: {} } }, "proactive"), /không hợp lệ/);
});

test("tìm không dấu, không phân biệt hoa/thường, giữ số 0 và tìm trên khách hàng/MST/hợp đồng/nguồn", () => {
  const rows = [row(2), row(3, { ctv: "CTV B", customer: "Khách khác", tax: "9999", contract: "ABC" })];
  for (const query of ["HUYEN", "  chi    huyen ", "dang ha", "0919733647", "001234", "0001/hd"])
    assert.deepEqual(filterExcluded(rows, { ...EMPTY_EXCLUDED_FILTERS, query }, "CTV"), [rows[0]]);
  assert.deepEqual(filterExcluded(rows, { ...EMPTY_EXCLUDED_FILTERS, query: "không tồn tại" }, "CTV"), []);
  assert.equal(rows[0].ctv, "Chị Huyền\n0919733647");
});

test("kết hợp nguồn và nhiều lý do; phân biệt tên trùng khác điện thoại và nguồn trống; chủ động lấy đúng trường nguồn", () => {
  const rows = [row(2), row(3, { ctv: "Chị Huyền\n0900000000" }), row(4, { ctv: "", reasons: ["Ngoài kỳ", "Hoa hồng 0%"] })];
  assert.deepEqual(filterExcluded(rows, { query: "huyen", source: JSON.stringify(rows[0].ctv), reason: rows[0].reasons[0] }, "CTV"), [rows[0]]);
  assert.deepEqual(filterExcluded(rows, { query: "", source: JSON.stringify(""), reason: "Hoa hồng 0%" }, "CTV"), [rows[2]]);
  assert.deepEqual(filterExcluded(rows, { query: "huyen", source: JSON.stringify(""), reason: "" }, "CTV"), []);
  const pro = row(5, { source: "Chủ động" });
  assert.deepEqual(filterExcluded([pro], { query: "chu dong", source: JSON.stringify("Chủ động"), reason: "" }, "chủ động"), [pro]);
});
