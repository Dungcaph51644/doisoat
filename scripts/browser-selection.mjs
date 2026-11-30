import { chromium, expect } from "@playwright/test";
import AxeBuilder from "@axe-core/playwright";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import ExcelJS from "exceljs";
import { PROACTIVE_COLUMNS } from "../src/lib/proactive.js";

const base = process.argv[2] || "http://127.0.0.1:5176/";
const browser = await chromium.launch({ channel: "chrome", headless: true, args: ["--no-proxy-server"] });
const context = await browser.newContext({ viewport: { width: 1600, height: 1100 }, acceptDownloads: true });
const page = await context.newPage(), errors = [];
page.on("pageerror", (e) => errors.push(e.message));
const status = (section, count, total) => expect(section.locator(".selection-toolbar strong")).toHaveText(`Đã chọn ${count}/${total} hợp đồng để xuất`);
const busyDone = (message) => page.getByText(message, { exact: true }).waitFor({ state: "hidden" });
async function exportAndRead(section, name, path) {
  const pending = page.waitForEvent("download");
  await section.getByRole("button", { name, exact: true }).click();
  await (await pending).saveAs(path);
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(path);
  return workbook;
}
try {
  await page.goto(base, { waitUntil: "domcontentloaded" });
  await busyDone("Đang đọc thiết lập đã lưu…");
  await page.getByLabel("Nhân viên kinh doanh CTV", { exact: true }).fill("Chu Anh Dũng");
  await page.getByLabel("Kế toán phụ trách CTV", { exact: true }).fill("Lê Minh Hà");
  const ctv = page.locator(".main-shell").filter({ has: page.locator(".details-table") });
  await page.getByLabel("Ngày bắt đầu", { exact: true }).fill("2026-10-21");
  await page.getByLabel("Ngày kết thúc", { exact: true }).fill("2026-11-20");
  await page.getByLabel("Dữ liệu chiết khấu đại lý", { exact: true }).setInputFiles(".private/fixtures/source.xlsx");
  await busyDone("Đang đọc cột nguồn và kiểm tra hợp đồng…");
  await page.getByLabel("Mẫu biên bản đối soát", { exact: true }).setInputFiles(".private/fixtures/template.xlsx");
  await busyDone("Đang kiểm tra cấu trúc và lưu mẫu…");
  await status(ctv, 8, 10);
  const ctvRows = ctv.locator(".details-table tbody tr");
  const removedContract = await ctvRows.first().locator(".contract-no").innerText();
  await ctvRows.first().getByRole("checkbox").uncheck();
  await ctvRows.last().getByRole("checkbox").uncheck();
  await status(ctv, 6, 10);
  await expect(ctv.locator(".stat-primary")).toContainText("3.444.000");
  await expect(ctv.locator(".ctv-summary .group-summary")).toHaveCount(2);
  await expect(ctv.locator(".details-table thead input")).toHaveJSProperty("indeterminate", true);
  const output = await exportAndRead(ctv, "Xuất file .xlsx", ".private/outputs/selection-ctv-check.xlsx");
  const summary = output.getWorksheet("Tổng_Hợp");
  assert.equal(summary.getCell("N10").result, 3444000);
  assert.equal(summary.getCell("B8").master.address, "B4");
  assert.equal(summary.getCell("B9").isMerged, false);
  assert.equal(output.getWorksheet("HTT").getCell("C5").result, 3444000);
  assert.equal(output.getWorksheet("dntt moi ").getCell("D17").result, 3444000);
  assert.equal(output.getWorksheet("dntt moi ").getCell("B12").value, "Ba triệu bốn trăm bốn mươi bốn nghìn đồng");
  const contracts = [4, 5, 6, 7, 8, 9].map((n) => summary.getCell(`E${n}`).value);
  assert.ok(!contracts.includes(removedContract));
  await ctv.getByRole("button", { name: "Bỏ chọn tất cả", exact: true }).click();
  await status(ctv, 0, 10);
  await expect(ctv.getByRole("button", { name: "Xuất file .xlsx", exact: true })).toBeDisabled();
  await expect(ctv.locator(".stat-primary")).toContainText("0");
  await ctvRows.first().getByRole("checkbox").focus();
  await page.keyboard.press("Space");
  await status(ctv, 1, 10);
  console.log("CTV: selected totals, CTV groups, merges, HTT, DNTT and keyboard verified");

  await page.getByRole("button", { name: "Khách hàng chủ động", exact: true }).click();
  const pro = page.locator(".proactive-page");
  await busyDone("Đang đọc mẫu chủ động đã lưu…");
  await pro.getByLabel("Ngày bắt đầu chủ động", { exact: true }).fill("2026-10-21");
  await pro.getByLabel("Ngày kết thúc chủ động", { exact: true }).fill("2026-11-20");
  await pro.getByLabel("Thống kê doanh thu — chủ động", { exact: true }).setInputFiles(".private/fixtures/proactive-source.xlsx");
  await expect(pro.locator(".proactive-table tbody tr")).toHaveCount(4);
  await pro.getByLabel("Mẫu biên bản chủ động", { exact: true }).setInputFiles(".private/fixtures/proactive-template.xlsx");
  await busyDone("Đang kiểm tra và lưu mẫu chủ động…");
  await pro.locator(".proactive-table tbody tr").first().getByRole("checkbox").uncheck();
  await status(pro, 3, 4);
  await expect(pro.locator(".stat-primary")).toContainText("1.404.000");
  await expect(pro.locator(".stats")).toContainText("9.360.000");
  const pOutput = await exportAndRead(pro, "Xuất file chủ động .xlsx", ".private/outputs/selection-proactive-check.xlsx");
  const detail = pOutput.getWorksheet("Chi tiết - Chủ động");
  assert.equal(detail.getCell("J6").result, 1404000);
  assert.equal(detail.getCell("H6").result, 9360000);
  assert.equal(detail.getCell("E3").value, "041126SDS-HNMJ2/2026");
  assert.equal(pOutput.getWorksheet("DNTT - Chủ động").getCell("D16").result, 1404000);
  assert.equal(pOutput.getWorksheet("DNTT - Chủ động").getCell("B10").value, "Một triệu bốn trăm lẻ bốn nghìn đồng");
  await page.getByRole("button", { name: "Lập biên bản", exact: true }).click();
  await status(ctv, 1, 10);
  await page.getByRole("button", { name: "Khách hàng chủ động", exact: true }).click();
  await status(pro, 3, 4);
  await pro.getByLabel("Ngày bắt đầu chủ động", { exact: true }).fill("2026-11-01");
  await status(pro, 3, 3);
  await pro.getByLabel("Ngày bắt đầu chủ động", { exact: true }).fill("2026-10-21");
  await status(pro, 4, 4);
  await pro.getByRole("button", { name: "Bỏ chọn tất cả", exact: true }).click();
  await expect(pro.getByRole("button", { name: "Xuất file chủ động .xlsx", exact: true })).toBeDisabled();
  await pro.getByRole("button", { name: "Chọn tất cả", exact: true }).click();

  // 25 rows span two pages; duplicate contract numbers have distinct selections.
  const synthetic = new ExcelJS.Workbook(), sheet = synthetic.addWorksheet("Nguồn kiểm thử");
  sheet.addRow(Object.values(PROACTIVE_COLUMNS));
  for (let i = 1; i <= 25; i++) {
    const r = { source: "Chủ động", customer: `Kiểm thử ${String(i).padStart(2, "0")}`, tax: `000000${i}`,
      contract: i <= 2 ? "DUP-0001" : `TEST-${i}`, package: "Gói thử", actual: 1000000,
      integration: 0, design: 0, rate: "15%", amount: 150000, paidAt: "2026/11/03", staff: "TEST" };
    sheet.addRow(Object.keys(PROACTIVE_COLUMNS).map((k) => r[k] || ""));
  }
  const payload = { name: "selection-test.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: Buffer.from(await synthetic.xlsx.writeBuffer()) };
  await pro.getByLabel("Thống kê doanh thu — chủ động", { exact: true }).setInputFiles(payload);
  await status(pro, 25, 25);
  const proRows = pro.locator(".proactive-table tbody tr");
  await expect(proRows).toHaveCount(20);
  await proRows.first().getByRole("checkbox").uncheck();
  await expect(proRows.nth(1).getByRole("checkbox")).toBeChecked();
  await status(pro, 24, 25);
  await pro.getByRole("button", { name: "Sau", exact: true }).click();
  await expect(proRows).toHaveCount(5);
  await proRows.first().getByRole("checkbox").uncheck();
  await status(pro, 23, 25);
  await pro.getByLabel("Tìm hợp đồng chủ động", { exact: true }).fill("Kiểm thử 02");
  await expect(proRows).toHaveCount(1);
  await pro.locator(".proactive-table thead input").uncheck();
  await status(pro, 22, 25);
  await pro.getByLabel("Tìm hợp đồng chủ động", { exact: true }).fill("");
  await status(pro, 22, 25);
  await expect(proRows.first().getByRole("checkbox")).not.toBeChecked();
  await expect(proRows.nth(1).getByRole("checkbox")).not.toBeChecked();
  await pro.locator(".proactive-table thead input").check();
  await status(pro, 25, 25);
  await pro.locator(".proactive-table thead input").uncheck();
  await status(pro, 0, 25);
  await pro.getByRole("button", { name: "Sau", exact: true }).click();
  await expect(proRows.getByRole("checkbox").first()).not.toBeChecked();
  await pro.getByRole("button", { name: "Chọn tất cả", exact: true }).click();
  await status(pro, 25, 25);
  const axe = await new AxeBuilder({ page }).withTags(["wcag2a", "wcag2aa"]).analyze();
  await fs.writeFile(".private/selection-accessibility.json", JSON.stringify(axe.violations.map(v => ({ id: v.id, nodes: v.nodes.map(n => ({ target: n.target, summary: n.failureSummary })) })), null, 2));
  assert.deepEqual(axe.violations.map((v) => v.id), []);
  await page.screenshot({ path: ".private/selection-desktop.png", fullPage: true });
  await page.setViewportSize({ width: 390, height: 844 });
  assert.equal(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth), true);
  await page.screenshot({ path: ".private/selection-mobile.png", fullPage: true });
  // Re-upload resets the prior selection rather than matching old row numbers.
  await pro.getByRole("button", { name: "Bỏ chọn tất cả", exact: true }).click();
  await pro.getByLabel("Thống kê doanh thu — chủ động", { exact: true }).setInputFiles(payload);
  await status(pro, 25, 25);
  assert.deepEqual(errors, []);
  console.log("PASS: both Excel exports, zero selection, duplicates, search, all pages, period/file reset, module retention, keyboard, accessibility and mobile");
} finally {
  await context.close();
  await browser.close();
}
