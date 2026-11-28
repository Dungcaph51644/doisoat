import test from "node:test";
import assert from "node:assert/strict";
import { contractRowId, selectedReconciliation } from "../src/lib/selection.js";
import { reconcile, summarizeCtv, paymentWarnings } from "../src/lib/reconcile.js";
import { reconcileProactive } from "../src/lib/proactive.js";

const start = "2026-10-21", end = "2026-11-20";
const row = (sourceRow, patch = {}) => ({
  sourceSheet: "Nguồn", sourceRow, ctv: "CTV A\n0901234567", key: "A",
  source: "Chủ động", contract: "00001", paidAt: start, rate: 0.15,
  actual: 1000000, revenue: 1000000, amount: 150000,
  financialErrors: [], warnings: [], ...patch,
});

test("chọn từng dòng trùng độc lập, tính lại nhóm CTV và tài khoản; không sửa nguồn", () => {
  const rows = [row(2), row(3), row(4, { ctv: "CTV B", key: "B", amount: 300000 }), row(5, { rate: 0 })];
  const base = reconcile({ records: rows }, start, end);
  const omitted = new Set([contractRowId(rows[0]), contractRowId(rows[2])]);
  const chosen = selectedReconciliation(base, omitted, reconcile);
  assert.deepEqual(chosen.included, [rows[1]]);
  assert.equal(chosen.total, 150000);
  assert.equal(chosen.groups.length, 1);
  assert.equal(chosen.groups[0].records.length, 1);
  assert.equal(chosen.groups[0].total, 150000);
  assert.equal(paymentWarnings(chosen.groups, {}).length, 1);
  assert.equal(base.included.length, 3);
  assert.equal(base.excluded.length, 1);
  assert.equal(base.total, 600000);
  assert.equal(selectedReconciliation(base, new Set(), reconcile), base);
});

test("chủ động chỉ cộng doanh thu/hoa hồng đã chọn và không chặn vì dòng lỗi đã bỏ tích", () => {
  const rows = [row(2), row(3, { actual: null, revenue: null, amount: null, financialErrors: ["Thiếu tiền"] }), row(4, { actual: 2000000, revenue: 1800000, amount: 270000 })];
  const base = reconcileProactive({ records: rows }, start, end);
  const chosen = selectedReconciliation(base, new Set([contractRowId(rows[1])]), reconcileProactive);
  assert.equal(chosen.included.length, 2);
  assert.equal(chosen.total, 420000);
  assert.equal(chosen.actualTotal, 3000000);
  assert.equal(chosen.revenueTotal, 2800000);
  assert.deepEqual(chosen.invalidRows, []);
  assert.equal(base.invalidRows.length, 1);
});

test("bỏ chọn tất cả cho tổng 0, không có nhóm hoặc dòng lỗi; sheet là một phần định danh", () => {
  const rows = [row(2), row(2, { sourceSheet: "Nguồn khác", amount: null })];
  assert.notEqual(contractRowId(rows[0]), contractRowId(rows[1]));
  const base = reconcile({ records: rows }, start, end);
  const chosen = selectedReconciliation(base, new Set(rows.map(contractRowId)), reconcile);
  assert.equal(chosen.total, 0);
  assert.deepEqual(chosen.included, []);
  assert.deepEqual(chosen.groups, []);
  assert.deepEqual(chosen.invalidAmounts, []);
  assert.equal(selectedReconciliation(undefined, new Set(), reconcile), undefined);
});

test("CTV cho chọn cả dòng tự loại 0%/40%/ngoài kỳ/ngày lỗi mà không tự loại lại; bỏ tích hoàn nguyên", () => {
  const rows = [row(2), row(3, { rate: 0, amount: 100000 }), row(4, { rate: 0.4, amount: 400000 }),
    row(5, { paidAt: "2026-10-01", amount: 200000 }), row(6, { paidAt: null, rawDate: "ngày lỗi", rate: null, rawRate: "chưa rõ", amount: 300000 }),
    row(7, { paidAt: null, amount: null })];
  const base = reconcile({ records: rows }, start, end);
  const omitted = new Set(base.excluded.map(contractRowId));
  const initial = selectedReconciliation(base, omitted, summarizeCtv, true);
  assert.equal(initial.included.length, 1);
  for (const r of base.excluded.slice(0, 4)) omitted.delete(contractRowId(r));
  const chosen = selectedReconciliation(base, omitted, summarizeCtv, true);
  assert.equal(chosen.included.length, 5);
  assert.equal(chosen.total, 1150000);
  assert.equal(chosen.excluded.length, 5);
  assert.equal(chosen.included.filter((r) => r.reasons?.length).length, 4);
  assert.equal(chosen.invalidAmounts.length, 0);
  omitted.delete(contractRowId(base.excluded[4]));
  assert.equal(selectedReconciliation(base, omitted, summarizeCtv, true).invalidAmounts.length, 1);
  const reset = selectedReconciliation(base, new Set(base.excluded.map(contractRowId)), summarizeCtv, true);
  assert.equal(reset.total, base.total);
  assert.equal(reset.included.length, 1);
});
