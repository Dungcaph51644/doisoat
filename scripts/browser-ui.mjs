import { chromium, expect } from "@playwright/test";
import AxeBuilder from "@axe-core/playwright";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import ExcelJS from "exceljs";

// Production UI regression check. All account/person values are test data.
const base = process.argv[2] || "http://127.0.0.1:5182/";
const origin = new URL(base).origin;
await fs.mkdir(".private/outputs", { recursive: true });
const browser = await chromium.launch({ channel: "chrome", headless: true, args: ["--no-proxy-server"] });
const context = await browser.newContext({ viewport: { width: 1600, height: 1100 }, acceptDownloads: true });
const page = await context.newPage();
page.setDefaultTimeout(120000);
const errors = [], external = [], accessibility = [];
page.on("pageerror", (error) => errors.push(error.message));
page.on("request", (request) => {
  if (!/^(blob:|data:)/.test(request.url()) && new URL(request.url()).origin !== origin) external.push(request.url());
});
// Hold only the first source worker message so the busy state can be inspected
// deterministically, without replacing the real parser or changing its result.
await context.addInitScript(() => {
  const nativePostMessage = Worker.prototype.postMessage;
  Worker.prototype.postMessage = function (...args) {
    if (window.__holdSourceForUi && args[0]?.task === "source") {
      window.__releaseSourceForUi = () => { window.__holdSourceForUi = false; nativePostMessage.apply(this, args); };
    } else nativePostMessage.apply(this, args);
  };
});
const ctv = page.locator(".main-shell:not(.proactive-page)");
const proactive = page.locator(".proactive-page");
async function idle() { await expect(page.locator(".processing-state:visible")).toHaveCount(0); }
async function noOverflow() {
  assert.equal(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth), true, "Document must not overflow horizontally");
}
async function screenshot(name, section) {
  await page.evaluate(() => window.scrollTo(0, 0));
  if (section) await section.screenshot({ path: `.private/ui-${name}.png` });
  else await page.screenshot({ path: `.private/ui-${name}.png`, fullPage: true });
}
async function axe(name) {
  const result = await new AxeBuilder({ page }).withTags(["wcag2a", "wcag2aa"]).analyze();
  const violations = result.violations.map((violation) => ({ id: violation.id, impact: violation.impact, nodes: violation.nodes.map((node) => ({ target: node.target, summary: node.failureSummary })) }));
  accessibility.push({ state: name, violations });
  if (violations.length) console.error(`ACCESSIBILITY ${name}`, JSON.stringify(violations));
}
async function dock(section) {
  const target = section.locator(".export-dock");
  await expect(target).toBeVisible();
  const bounds = await target.boundingBox(), viewport = page.viewportSize();
  assert.ok(bounds.x >= 0 && bounds.y >= 0 && bounds.x + bounds.width <= viewport.width + 1 && bounds.y + bounds.height <= viewport.height + 1, "Export dock remains in viewport");
  await expect(target.getByRole("button", { name: /^Xuất Excel(?: chủ động)?$/ })).toBeVisible();
}
async function keyboardTabs(section, prefix, keys) {
  const first = section.locator(`[role="tab"]#${prefix}-${keys[0]}`);
  await first.click(); await first.focus();
  await page.keyboard.press("ArrowRight");
  await expect(section.locator(`#${prefix}-${keys[1]}`)).toBeFocused();
  await expect(section.locator(`#${prefix}-${keys[1]}`)).toHaveAttribute("aria-selected", "true");
  await page.keyboard.press("End");
  await expect(section.locator(`#${prefix}-${keys.at(-1)}`)).toBeFocused();
  await page.keyboard.press("Home"); await expect(first).toBeFocused();
  await expect(section.locator('[role="tab"][tabindex="0"]')).toHaveCount(1);
}
async function stickyHeader(section, table) {
  const scroller = section.locator(".table-scroll").filter({ has: page.locator(table) });
  const header = scroller.locator("th").first();
  await expect(header).toHaveCSS("position", "sticky");
  await scroller.evaluate((element) => { element.scrollTop = 90; });
  await expect.poll(async () => {
    const top = await scroller.evaluate((element) => element.getBoundingClientRect().top);
    const bounds = await header.boundingBox(); return Math.abs(bounds.y - top);
  }).toBeLessThan(2);
  await scroller.evaluate((element) => { element.scrollTop = 0; });
}
async function exportBook(section, path) {
  const button = section.locator(".export-dock").getByRole("button", { name: /^Xuất Excel(?: chủ động)?$/ });
  await expect(button).toBeEnabled();
  const [download] = await Promise.all([page.waitForEvent("download"), button.click()]);
  await download.saveAs(path);
  const workbook = new ExcelJS.Workbook(); await workbook.xlsx.readFile(path);
  return workbook;
}
try {
  await page.goto(base, { waitUntil: "domcontentloaded" });
  await idle(ctv); await idle(proactive);
  await expect(ctv.getByText("Bắt đầu kỳ đối soát mới", { exact: true })).toBeVisible();
  await expect(ctv.getByRole("link", { name: "Tải mẫu biên bản CTV", exact: true })).toBeVisible();
  await expect(ctv.locator(".workflow-step")).toHaveCount(4);
  await dock(ctv); await noOverflow(); await screenshot("desktop-empty"); await axe("desktop-empty");
  await page.keyboard.press("Tab");
  await expect(page.getByRole("link", { name: "Đến nội dung chính", exact: true })).toBeFocused();
  await page.keyboard.press("Enter");
  await expect(ctv.locator("main")).toBeFocused();

  await ctv.getByLabel("Dữ liệu chiết khấu đại lý", { exact: true }).setInputFiles({ name: "invalid.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: Buffer.from("This is not an Excel workbook") });
  await expect(ctv.locator(".notice.error")).toBeVisible();
  await screenshot("desktop-error");
  await ctv.getByRole("button", { name: "Đóng thông báo lỗi", exact: true }).click();
  await ctv.getByLabel("Ngày bắt đầu", { exact: true }).fill("2026-10-21");
  await ctv.getByLabel("Ngày kết thúc", { exact: true }).fill("2026-11-20");
  await page.evaluate(() => { window.__holdSourceForUi = true; });
  await ctv.getByLabel("Dữ liệu chiết khấu đại lý", { exact: true }).setInputFiles(".private/fixtures/source.xlsx");
  await expect(page.locator(".processing-state:visible")).toBeVisible();
  await expect(ctv.getByLabel("Dữ liệu chiết khấu đại lý", { exact: true })).toBeDisabled();
  await expect(page.locator(".processing-state:visible .processing-skeleton span")).toHaveCount(3);
  await screenshot("desktop-processing");
  await page.evaluate(() => window.__releaseSourceForUi());
  await expect(ctv.locator(".details-table tbody tr")).toHaveCount(8); await idle(ctv);
  await ctv.getByLabel("Mẫu biên bản đối soát", { exact: true }).setInputFiles("public/templates/Mau_bien_ban_doi_soat_CTV.xlsx");
  await idle(ctv);
  await ctv.getByLabel("Nhân viên kinh doanh CTV", { exact: true }).fill("TEST NHÂN VIÊN");
  await ctv.getByLabel("Kế toán phụ trách CTV", { exact: true }).fill("TEST KẾ TOÁN");
  await ctv.getByLabel("Ngày lập giấy đề nghị thanh toán", { exact: true }).fill("2026-11-30");
  await expect(ctv.locator(".stat-primary")).toContainText("4.974.000");
  await expect(ctv.locator(".ctv-cell")).toHaveCount(3);
  await expect(ctv.locator(".ctv-summary .group-summary")).toHaveCount(3);
  const group = ctv.locator(".group-summary").first();
  await group.getByRole("button").click();
  await expect(group.getByRole("button")).toHaveAttribute("aria-expanded", "true");
  await expect(group.locator(".group-summary-detail li")).toHaveCount(6);
  await group.getByRole("button").click();
  await keyboardTabs(ctv, "ctv-tab", ["details", "excluded", "warnings", "mapping"]);
  await ctv.getByRole("tab", { name: "Bị loại 2", exact: true }).click();
  const excluded = ctv.locator(".excluded-table tbody input").first();
  await excluded.check();
  await expect(ctv.locator(".selection-toolbar strong")).toContainText("9/10");
  await ctv.getByLabel("Tìm hợp đồng bị loại CTV", { exact: true }).fill("NO-MATCH-UI-TEST");
  await expect(ctv.locator(".excluded-table")).toContainText("Không có dòng phù hợp bộ lọc");
  await expect(ctv.locator(".selection-toolbar strong")).toContainText("9/10");
  await ctv.getByLabel("Tìm hợp đồng bị loại CTV", { exact: true }).fill("");
  await expect(excluded).toBeChecked(); await excluded.uncheck();
  await ctv.getByRole("tab", { name: "Chi tiết hợp đồng 8", exact: true }).click();
  await stickyHeader(ctv, ".details-table");

  const modalTrigger = page.getByRole("button", { name: "Thông tin thanh toán", exact: true });
  await modalTrigger.click();
  const dialog = page.getByRole("dialog", { name: "Thông tin thanh toán", exact: true });
  await expect(dialog).toBeVisible();
  for (let index = 0; index < 18; index++) {
    await page.keyboard.press(index > 12 ? "Shift+Tab" : "Tab");
    assert.equal(await page.evaluate(() => !!document.activeElement?.closest("dialog[open]")), true, "Modal traps keyboard focus");
  }
  await screenshot("desktop-payments"); await axe("payment-modal");
  await page.keyboard.press("Escape"); await expect(dialog).toHaveCount(0); await expect(modalTrigger).toBeFocused();
  const ctvBook = await exportBook(ctv, ".private/outputs/ui-ctv.xlsx");
  assert.equal(ctvBook.getWorksheet("Tổng_Hợp").getCell("N12").result, 4974000);
  assert.equal(ctvBook.getWorksheet("Tổng_Hợp").getCell("L12").result, 16580000);
  assert.equal(ctvBook.getWorksheet("dntt moi ").getCell("C17").value, "TT hoa hồng CTV kỳ 21/10/2026–20/11/2026");
  await expect(ctv.locator(".toast")).toContainText("Đã xuất 8 hợp đồng");
  await screenshot("desktop-ctv-success"); await axe("desktop-ctv"); await dock(ctv); await noOverflow();
  console.log("PASS desktop CTV: empty/error/busy, 8 contracts / 3 CTV / 4.974.000, tabs, groups, modal, excluded selection, Excel reopen");

  await page.setViewportSize({ width: 390, height: 844 });
  await noOverflow(); await dock(ctv); await stickyHeader(ctv, ".details-table");
  await screenshot("mobile-ctv"); await axe("mobile-ctv");
  const upload = ctv.locator(".upload-card").first();
  const transfer = await page.evaluateHandle(() => { const transfer = new DataTransfer(); transfer.items.add(new File(["test"], "test.xlsx")); return transfer; });
  await upload.dispatchEvent("dragenter", { dataTransfer: transfer });
  await expect(upload).toHaveClass(/dragover/);
  await upload.locator(".upload-copy").dispatchEvent("dragenter", { dataTransfer: transfer });
  await upload.locator(".upload-copy").dispatchEvent("dragleave", { dataTransfer: transfer });
  await expect(upload).toHaveClass(/dragover/);
  await screenshot("mobile-drag", upload);
  await upload.dispatchEvent("dragleave", { dataTransfer: transfer });
  await expect(upload).not.toHaveClass(/dragover/); await transfer.dispose();

  await page.getByRole("button", { name: "Khách hàng chủ động", exact: true }).click();
  await expect(proactive).toBeVisible();
  await proactive.getByLabel("Ngày bắt đầu chủ động", { exact: true }).fill("2026-10-21");
  await proactive.getByLabel("Ngày kết thúc chủ động", { exact: true }).fill("2026-11-20");
  await proactive.getByLabel("Thống kê doanh thu — chủ động", { exact: true }).setInputFiles(".private/fixtures/proactive-source.xlsx");
  await expect(proactive.locator(".proactive-table tbody tr")).toHaveCount(4); await idle(proactive);
  await proactive.getByLabel("Mẫu biên bản chủ động", { exact: true }).setInputFiles("public/templates/Mau_bien_ban_doi_soat_Chu_dong.xlsx");
  await idle(proactive);
  await proactive.getByLabel("Nhân viên kinh doanh chủ động", { exact: true }).fill("TEST NHÂN VIÊN");
  await proactive.getByLabel("Kế toán phụ trách chủ động", { exact: true }).fill("TEST KẾ TOÁN");
  await proactive.getByLabel("Ngày lập đề nghị chủ động", { exact: true }).fill("2026-11-30");
  await expect(proactive.locator(".stat-primary")).toContainText("3.429.000");
  await expect(proactive.locator(".stats")).toContainText("22.860.000");
  await keyboardTabs(proactive, "proactive-tab", ["details", "excluded", "warnings", "comparison", "mapping"]);
  const proBook = await exportBook(proactive, ".private/outputs/ui-proactive.xlsx");
  assert.equal(proBook.getWorksheet("Chi tiết - Chủ động").getCell("J7").result, 3429000);
  assert.equal(proBook.getWorksheet("DNTT - Chủ động").getCell("D16").result, 3429000);
  await expect(proactive.locator(".toast")).toContainText("Đã xuất");
  await noOverflow(); await dock(proactive); await stickyHeader(proactive, ".proactive-table");
  await screenshot("mobile-proactive"); await axe("mobile-proactive");
  await page.setViewportSize({ width: 1600, height: 1100 });
  await noOverflow(); await dock(proactive); await screenshot("desktop-proactive"); await axe("desktop-proactive");
  console.log("PASS proactive: 4 contracts / 3.429.000, shared metadata, keyboard tabs, responsive tables and Excel reopen");

  for (const width of [320, 768, 1024, 1280]) {
    await page.setViewportSize({ width, height: 900 });
    await noOverflow(); await dock(proactive);
    for (const metric of await proactive.locator('.metric-number').all()) {
      const fits = await metric.evaluate((element) => {
        const number = element.getBoundingClientRect(), card = element.closest('.stat').getBoundingClientRect();
        return number.right <= card.right - 6 && number.left >= card.left;
      });
      assert.ok(fits, `Metric must remain fully visible at ${width}px`);
    }
  }

  // Give finite entrances time to finish, then reject idle decorative loops.
  await page.waitForTimeout(700);
  const loops = await page.evaluate(() => document.getAnimations().filter((animation) => animation.playState === "running" && animation.effect?.getTiming().iterations === Infinity && !animation.effect?.target?.closest?.(".processing-state,.draft-status")).map((animation) => ({ name: animation.animationName, target: animation.effect?.target?.className })));
  assert.deepEqual(loops, [], "Idle page should have no running decorative loop");
  await page.emulateMedia({ reducedMotion: "reduce" });
  const motion = await proactive.locator(".metric-number").first().evaluate((element) => ({ duration: getComputedStyle(element).animationDuration, iteration: getComputedStyle(element).animationIterationCount }));
  assert.ok(parseFloat(motion.duration) <= 0.001, `Reduced metric motion duration: ${motion.duration}`);
  assert.equal(motion.iteration, "1");
  const transition = await proactive.locator(".export-dock-button").evaluate((element) => getComputedStyle(element).transitionDuration);
  assert.ok(transition.split(",").every((duration) => parseFloat(duration) <= 0.001), "Reduced button transition duration");
  await fs.writeFile(".private/ui-accessibility.json", JSON.stringify(accessibility, null, 2));
  assert.deepEqual(errors, [], "No browser JavaScript errors");
  assert.deepEqual(external, [], "No external network requests");
  assert.equal(accessibility.reduce((sum, item) => sum + item.violations.length, 0), 0, "No WCAG A/AA violations across checked states");
  console.log(JSON.stringify({ status: "PASS", screenshots: " .private/ui-*.png", accessibilityStates: accessibility.length, pageErrors: errors.length, externalRequests: external.length, reducedMotion: motion, checks: ["desktop1600/mobile390", "empty/error/busy/success", "drag nesting", "keyboard tabs", "native modal focus trap/Escape", "sticky table header", "exact metrics", "excluded selection", "independent XLSX reopen", "idle motion finite"] }, null, 2));
} catch (error) {
  await fs.writeFile(".private/ui-accessibility.json", JSON.stringify(accessibility, null, 2));
  await page.screenshot({ path: ".private/ui-failure.png", fullPage: true }).catch(() => {});
  console.error("UI CHECK FAILED", error.message, "\n", await page.locator("body").innerText().catch(() => "No DOM"));
  throw error;
} finally {
  await context.close(); await browser.close();
}
