import { chromium } from "@playwright/test";
import fs from "node:fs/promises";
import assert from "node:assert/strict";
import { pathToFileURL } from "node:url";
const dir =
  process.argv[2] ||
  ".private/quicklook/Bien_ban_doi_soat_CTV_2026-10-21_2026-11-20.xlsx.qlpreview";
const preview = await fs.readFile(`${dir}/Preview.html`, "utf8");
const sheetFiles = new Map(
  [
    ...preview.matchAll(
      /<div class="TabHeader">([^<]*)<\/div><a href="([^"]+)"/g,
    ),
  ].map((match) => [match[1].trim(), match[2]]),
);
const browser = await chromium.launch({ channel: "chrome", headless: true });
try {
  const page = await browser.newPage({
    viewport: { width: 2300, height: 1000 },
  });
  for (const [name, label] of [
    ["Tong_Hop", "Tổng_Hợp"],
    ["HTT", "HTT"],
    ["DNTT", "dntt moi"],
  ]) {
    const file = sheetFiles.get(label);
    assert.ok(file, `Native preview missing sheet ${label}`);
    await page.goto(pathToFileURL(`${process.cwd()}/${dir}/${file}`).href, {
      waitUntil: "domcontentloaded",
    });
    assert.match(await page.locator("body").innerText(), /4\.974\.000/);
    if (name === "Tong_Hop") {
      assert.equal(await page.locator('td[rowspan="6"]').count(), 1);
      assert.match(await page.locator("body").innerText(), /036177021626/);
    }
    if (name === "DNTT") {
      assert.match(
        await page.locator("body").innerText(),
        /Bốn triệu chín trăm bảy mươi bốn nghìn đồng/,
      );
      assert.equal(
        await page
          .locator("tr")
          .filter({ hasText: /TT hoa hồng CTV kỳ/ })
          .count(),
        2,
      );
      assert.equal(
        await page
          .locator("tr")
          .filter({ hasText: /TT hoa hồng CTV (Anh|Chị)/ })
          .count(),
        0,
      );
    }
    await page
      .locator("table")
      .screenshot({ path: `.private/preview-${name}.png` });
    console.log(`Native macOS Excel preview ${name}: PASS`);
  }
} finally {
  await browser.close();
}
