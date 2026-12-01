import { chromium, expect } from "@playwright/test";
import AxeBuilder from "@axe-core/playwright";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import ExcelJS from "exceljs";
import { readSource, reconcile, ctvInfo } from "../src/lib/reconcile.js";

const base = process.argv[2] || "http://127.0.0.1:5176/";
const browser = await chromium.launch({ channel: "chrome", headless: true, args: ["--no-proxy-server"] });
const context = await browser.newContext({ viewport: { width: 1600, height: 1100 }, acceptDownloads: true });
const page = await context.newPage(), errors = [];
page.setDefaultTimeout(120000);
page.on("pageerror", (e) => errors.push(e.message));
const original = reconcile(await readSource(await fs.readFile(".private/fixtures/source.xlsx")), "2026-10-21", "2026-11-20");
const totalWithExcluded = original.total + original.excluded.reduce((sum, row) => sum + row.amount, 0);
const busyDone = (message) => page.getByText(message, { exact: true }).waitFor({ state: "hidden" });
try {
  await page.goto(base, { waitUntil: "domcontentloaded" });
  await busyDone("Đang đọc thiết lập đã lưu…");
  await page.getByLabel("Nhân viên kinh doanh CTV", { exact: true }).fill("Chu Anh Dũng");
  await page.getByLabel("Kế toán phụ trách CTV", { exact: true }).fill("Lê Minh Hà");
  await page.getByLabel("Ngày bắt đầu", { exact: true }).fill("2026-10-21");
  await page.getByLabel("Ngày kết thúc", { exact: true }).fill("2026-11-20");
  await page.getByLabel("Dữ liệu chiết khấu đại lý", { exact: true }).setInputFiles(".private/fixtures/source.xlsx");
  await busyDone("Đang đọc cột nguồn và kiểm tra hợp đồng…");
  await page.getByLabel("Mẫu biên bản đối soát", { exact: true }).setInputFiles(".private/fixtures/template.xlsx");
  await busyDone("Đang kiểm tra cấu trúc và lưu mẫu…");
  const ctv = page.locator(".main-shell:not(.proactive-page)");
  await expect(ctv.locator(".selection-toolbar strong")).toHaveText("Đã chọn 8/10 hợp đồng để xuất");
  await page.getByRole("button", { name: "Thông tin thanh toán", exact: true }).click();
  let people = page.locator(".payment-person");
  await expect(people).toHaveCount(3);
  const quang = people.first();
  await expect(quang.getByLabel("Số tài khoản", { exact: true })).toHaveValue("");
  await expect(quang.getByLabel("Chọn tài khoản từ mẫu", { exact: true })).toContainText("1 tài khoản khớp CTV");
  await quang.getByLabel("Chọn tài khoản từ mẫu", { exact: true }).selectOption("HTT!E3");
  await expect(quang.getByLabel("Số tài khoản", { exact: true })).toHaveValue("0339708304");
  await expect(quang.getByLabel("Tên chủ tài khoản", { exact: true })).toHaveValue("LE VAN QUANG");
  await expect(quang.getByLabel("Ngân hàng", { exact: true })).toHaveValue("VpBank");
  await expect(people.nth(1).getByLabel("Số tài khoản", { exact: true })).toHaveValue("");
  const axe = await new AxeBuilder({ page }).withTags(["wcag2a", "wcag2aa"]).analyze();
  await fs.writeFile(".private/ctv-payment-accessibility.json", JSON.stringify(axe.violations.map(v => ({ id: v.id, nodes: v.nodes.map(n => ({ target: n.target, summary: n.failureSummary })) })), null, 2));
  assert.deepEqual(axe.violations.map((v) => v.id), []);
  await page.screenshot({ path: ".private/ctv-payment-picker.png", fullPage: true });
  await page.getByRole("button", { name: "Lưu thông tin", exact: true }).click();
  await busyDone("Đang lưu thông tin thanh toán…");
  await page.getByRole("button", { name: "Đóng thông tin thanh toán", exact: true }).click();
  await page.getByRole("tab", { name: "Bị loại 2", exact: true }).click();
  const excluded = ctv.locator(".excluded-table tbody tr");
  await expect(ctv.getByRole("columnheader", { name: "Nguồn / Đại lý, CTV", exact: true })).toBeVisible();
  for (const [index, record] of original.excluded.entries()) {
    const origin = ctvInfo(record.ctv), sourceCell = excluded.nth(index).locator("td").nth(2);
    await expect(sourceCell).toContainText(record.ctv ? origin.name : "Chưa có tên nguồn");
    if (origin.phone) await expect(sourceCell).toContainText(origin.phone);
    for (const reason of record.reasons) await expect(excluded.nth(index)).toContainText(reason);
  }
  await page.screenshot({ path: ".private/ctv-excluded-source.png", fullPage: true });
  await expect(excluded.getByRole("checkbox")).toHaveCount(2);
  for (const checkbox of await excluded.getByRole("checkbox").all()) await expect(checkbox).not.toBeChecked();
  await excluded.first().getByRole("checkbox").check();
  await expect(ctv.locator(".selection-toolbar strong")).toHaveText("Đã chọn 9/10 hợp đồng để xuất");
  await expect(excluded.first()).toContainText("Đã chọn vào đối soát");
  await page.getByRole("tab", { name: "Chi tiết hợp đồng 9", exact: true }).click();
  await expect(ctv.locator(".details-table tbody tr")).toHaveCount(9);
  await expect(ctv.locator(".details-table .manual-selection-label")).toHaveCount(1);
  // The row intentionally disappears from Details when its override is removed.
  await ctv.locator(".details-table tbody tr").filter({ has: page.locator(".manual-selection-label") }).getByRole("checkbox").click();
  await expect(ctv.locator(".details-table tbody tr")).toHaveCount(8);
  await page.getByRole("tab", { name: "Bị loại 2", exact: true }).click();
  await ctv.locator(".excluded-table thead input").check();
  await expect(ctv.locator(".selection-toolbar strong")).toHaveText("Đã chọn 10/10 hợp đồng để xuất");
  await expect(ctv.locator(".stat-primary")).toContainText(new Intl.NumberFormat("vi-VN").format(totalWithExcluded));
  const downloadPromise = page.waitForEvent("download");
  await ctv.getByRole("button", { name: "Xuất file .xlsx", exact: true }).click();
  const path = ".private/outputs/ctv-selected-excluded-and-template-account.xlsx";
  await (await downloadPromise).saveAs(path);
  const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(path);
  const summary = wb.getWorksheet("Tổng_Hợp"), htt = wb.getWorksheet("HTT");
  assert.equal(summary.getCell("N14").result, totalWithExcluded);
  const exportedContracts = Array.from({ length: 10 }, (_, i) => summary.getCell(`E${i + 4}`).value);
  for (const row of original.excluded) {
    const index = exportedContracts.indexOf(row.contract);
    assert.ok(index >= 0);
    assert.equal(summary.getCell(`Q${index + 4}`).value, null);
  }
  assert.equal(htt.getCell("E3").value, "0339708304\nLE VAN QUANG\nVpBank");
  assert.equal(wb.getWorksheet("dntt moi ").getCell("D17").result, totalWithExcluded);
  assert.equal(wb.getWorksheet("dntt moi ").getCell("A7").value, "Kính gửi: Giám đốc Công ty Cổ phần đầu tư CN&TM Softdreams");
  // The exported multi-row HTT is reusable, and choosing a new template does
  // not overwrite bank details already saved for the CTV.
  await page.getByLabel("Mẫu biên bản đối soát", { exact: true }).setInputFiles(path);
  await busyDone("Đang kiểm tra cấu trúc và lưu mẫu…");
  await expect(ctv.locator(".selection-toolbar strong")).toHaveText("Đã chọn 10/10 hợp đồng để xuất");
  await expect(ctv.locator(".draft-status strong")).toContainText("Đã lưu bản nháp");
  await page.reload();
  await busyDone("Đang đọc thiết lập đã lưu…");
  await page.getByLabel("Dữ liệu chiết khấu đại lý", { exact: true }).setInputFiles(".private/fixtures/source.xlsx");
  await busyDone("Đang đọc cột nguồn và kiểm tra hợp đồng…");
  await expect(ctv.locator(".selection-toolbar strong")).toHaveText("Đã chọn 8/10 hợp đồng để xuất");
  await page.getByRole("button", { name: "Thông tin thanh toán", exact: true }).click();
  people = page.locator(".payment-person");
  await expect(people.first().getByLabel("Số tài khoản", { exact: true })).toHaveValue("0339708304");
  await expect(people.first().getByLabel("Chọn tài khoản từ mẫu", { exact: true })).toContainText("0339708304");
  await page.setViewportSize({ width: 390, height: 844 });
  assert.equal(await page.locator("dialog").evaluate((element) => element.scrollWidth <= element.clientWidth), true);
  assert.deepEqual(errors, []);
  console.log("PASS: template account opt-in/persistence, blank unmatched CTV, excluded default off, individual/select-all/revert, amounts and Excel notes, exported template reuse, mobile");
} finally {
  await context.close(); await browser.close();
}
