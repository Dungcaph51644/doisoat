import { chromium } from "@playwright/test";
import AxeBuilder from "@axe-core/playwright";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import ExcelJS from "exceljs";
const browser = await chromium.launch({
  channel: "chrome",
  headless: true,
  args: ["--no-proxy-server"],
});
const context = await browser.newContext({
  viewport: { width: 1600, height: 1100 },
  acceptDownloads: true,
});
const page = await context.newPage();
const errors = [],
  foreignRequests = [];
page.on("pageerror", (e) => errors.push(e.message));
const base =
  process.argv[2] || process.env.TEST_URL || "http://127.0.0.1:5174/";
page.on("request", (r) => {
  if (!r.url().startsWith(base) && !/^(blob:|data:)/.test(r.url()))
    foreignRequests.push(r.url());
});
try {
  console.log("Opening production build", base);
  await page.goto(base, { waitUntil: "domcontentloaded", timeout: 60000 });
  console.log("Page loaded");
  await page.getByLabel("Nhân viên kinh doanh CTV", { exact: true }).fill("Chu Anh Dũng");
  await page.getByLabel("Kế toán phụ trách CTV", { exact: true }).fill("Lê Minh Hà");
  await page
    .getByText("Đang đọc thiết lập đã lưu…", { exact: true })
    .waitFor({ state: "hidden" });
  await page
    .locator('input[aria-label="Dữ liệu chiết khấu đại lý"]')
    .setInputFiles(".private/fixtures/source.xlsx");
  await page
    .getByText("Đang đọc cột nguồn và kiểm tra hợp đồng…", { exact: true })
    .waitFor({ state: "hidden" });
  await page
    .locator('input[aria-label="Mẫu biên bản đối soát"]')
    .setInputFiles(".private/fixtures/template.xlsx");
  await page
    .getByRole("button", { name: "Xuất file .xlsx", exact: true })
    .waitFor();
  await page
    .getByText("Đang kiểm tra cấu trúc và lưu mẫu…", { exact: true })
    .waitFor({ state: "hidden" });
  assert.equal(await page.locator(".details-table tbody tr").count(), 8);
  assert.equal(await page.locator(".ctv-cell").count(), 3);
  assert.equal(
    await page.locator(".ctv-cell").first().getAttribute("rowspan"),
    "6",
  );
  console.log("Files loaded, counts verified");
  assert.match(await page.locator(".stat-primary").innerText(), /4\.974\.000/);
  await page.getByRole("tab", { name: "Bị loại 2", exact: true }).click();
  assert.match(await page.locator(".data-panel").innerText(), /nguồn thuế/);
  assert.match(await page.locator(".data-panel").innerText(), /chỉ ghi/);
  await page.getByRole("tab", { name: "Cảnh báo 6", exact: true }).click();
  assert.match(
    await page.locator(".warnings-list").innerText(),
    /999999999999/,
  );
  await page
    .getByRole("button", { name: "Thông tin thanh toán", exact: true })
    .click();
  const cards = page.locator(".payment-person");
  await cards
    .first()
    .getByLabel("Tên chủ tài khoản", { exact: true })
    .fill("TEST ACCOUNT — KHÔNG DÙNG THANH TOÁN");
  await cards
    .first()
    .getByLabel("Số tài khoản", { exact: true })
    .fill("000123456789");
  await cards
    .first()
    .getByLabel("Ngân hàng", { exact: true })
    .fill("NGÂN HÀNG KIỂM THỬ");
  await page
    .getByRole("button", { name: "Lưu thông tin", exact: true })
    .click();
  await page
    .getByText("Đã lưu thông tin thanh toán", { exact: true })
    .waitFor();
  await page
    .getByRole("button", { name: "Đóng thông tin thanh toán", exact: true })
    .click();
  console.log("Payments saved");
  await page
    .getByRole("tab", { name: "Chi tiết hợp đồng 8", exact: true })
    .click();
  await page.getByLabel("Tìm hợp đồng", { exact: true }).fill("036177021626");
  assert.equal(await page.locator(".details-table tbody tr").count(), 1);
  await page.getByLabel("Tìm hợp đồng", { exact: true }).fill("");
  await page.getByLabel("Ngày bắt đầu", { exact: true }).fill("2026-11-21");
  await page
    .getByText("Ngày bắt đầu phải trước hoặc trùng ngày kết thúc.", {
      exact: true,
    })
    .waitFor();
  assert.equal(
    await page
      .getByRole("button", { name: "Xuất file .xlsx", exact: true })
      .isDisabled(),
    true,
  );
  await page.getByLabel("Ngày bắt đầu", { exact: true }).fill("2026-10-21");
  await page
    .getByLabel("Ngày lập giấy đề nghị thanh toán", { exact: true })
    .fill("2026-11-21");
  const downloadP = page.waitForEvent("download");
  await page
    .getByRole("button", { name: "Xuất file .xlsx", exact: true })
    .click();
  const downloaded = await downloadP;
  console.log("Export downloaded");
  assert.equal(
    downloaded.suggestedFilename(),
    "Bien_ban_doi_soat_CTV_2026-10-21_2026-11-20.xlsx",
  );
  const dest = ".private/outputs/browser-export-test-accounts.xlsx";
  await downloaded.saveAs(dest);
  const independent = new ExcelJS.Workbook();
  await independent.xlsx.readFile(dest);
  assert.equal(
    independent.getWorksheet("Tổng_Hợp").getCell("N12").result,
    4974000,
  );
  assert.equal(
    independent.getWorksheet("Tổng_Hợp").getCell("L12").result,
    16580000,
  );
  assert.equal(
    independent.getWorksheet("dntt moi ").getCell("C17").value,
    "TT hoa hồng CTV kỳ 21/10/2026–20/11/2026",
  );
  assert.equal(
    independent.getWorksheet("dntt moi ").getCell("D17").result,
    4974000,
  );
  assert.equal(
    independent.getWorksheet("dntt moi ").getCell("A18").value,
    "Tổng cộng",
  );
  assert.match(
    independent.getWorksheet("HTT").getCell("E3").text,
    /^000123456789\nTEST ACCOUNT/,
  );
  assert.equal(independent.getWorksheet("HTT").getCell("E4").value, null);
  const axe = await new AxeBuilder({ page })
    .withTags(["wcag2a", "wcag2aa"])
    .analyze();
  await fs.writeFile(
    ".private/accessibility.json",
    JSON.stringify(
      axe.violations.map((v) => ({
        id: v.id,
        impact: v.impact,
        description: v.description,
        nodes: v.nodes.map((n) => ({
          target: n.target,
          summary: n.failureSummary,
        })),
      })),
      null,
      2,
    ),
  );
  await page.evaluate(() => window.scrollTo(0, 0));
  await page.screenshot({ path: ".private/desktop.png", fullPage: true });
  await page.locator('.main-shell:not([hidden]) .draft-status strong').filter({ hasText: 'Đã lưu bản nháp' }).waitFor();
  await page.reload();
  await page
    .getByText("Đang đọc thiết lập đã lưu…", { exact: true })
    .waitFor({ state: "hidden" });
  assert.equal(
    await page.getByRole("button", { name: "Thay mẫu", exact: true }).count(),
    1,
  );
  await page
    .getByRole("button", { name: "Thông tin thanh toán", exact: true })
    .click();
  assert.equal(
    await page
      .locator(".payment-person")
      .first()
      .getByLabel("Số tài khoản", { exact: true })
      .inputValue(),
    "000123456789",
  );
  await page
    .getByRole("button", { name: "Đóng thông tin thanh toán", exact: true })
    .click();
  await page.setViewportSize({ width: 390, height: 844 });
  await page.screenshot({ path: ".private/mobile.png", fullPage: true });
  assert.equal(
    await page.evaluate(
      () => document.documentElement.scrollWidth <= window.innerWidth,
    ),
    true,
  );
  assert.deepEqual(errors, []);
  assert.deepEqual(foreignRequests, []);
  console.log(
    JSON.stringify(
      {
        status: "PASS",
        scenarios: [
          "upload",
          "8 contracts / 3 CTV / 4974000",
          "excluded reasons",
          "phone warnings",
          "payment persistence",
          "leading zero account",
          "search",
          "invalid period blocks export",
          "download and independent Excel reopen",
          "saved template reload",
          "mobile overflow",
          "no external network",
        ],
        accessibilityViolations: axe.violations.length,
        errors,
      },
      null,
      2,
    ),
  );
} catch (e) {
  console.error(
    "BROWSER FAILURE",
    page.url(),
    await page
      .locator("body")
      .innerText()
      .catch(() => "no DOM"),
  );
  throw e;
} finally {
  await context.close();
  await browser.close();
}
