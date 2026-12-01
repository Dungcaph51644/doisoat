import { chromium, expect } from '@playwright/test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import { pathToFileURL } from 'node:url';
import ExcelJS from 'exceljs';

const base = process.argv[2] || 'http://127.0.0.1:5176/';
const browser = await chromium.launch({ channel: 'chrome', headless: true, args: ['--no-proxy-server'] });
const context = await browser.newContext({ viewport: { width: 1600, height: 1100 }, acceptDownloads: true });
const page = await context.newPage(), errors = [];
page.setDefaultTimeout(120000);
page.on('pageerror', error => errors.push(error.message));
await fs.mkdir('.private/outputs', { recursive: true });

async function downloadFile(control, filename, destination) {
  const pending = page.waitForEvent('download');
  await control.click();
  const file = await pending;
  assert.equal(file.suggestedFilename(), filename);
  await file.saveAs(destination);
  return destination;
}

try {
  await page.goto(base, { waitUntil: 'domcontentloaded' });
  await page.getByText('Đang đọc thiết lập đã lưu…', { exact: true }).waitFor({ state: 'hidden' });
  const ctvLink = page.getByRole('link', { name: 'Tải mẫu biên bản CTV', exact: true });
  await expect(ctvLink).toBeVisible();
  await page.getByLabel('Nhân viên kinh doanh CTV', { exact: true }).fill('Nguyễn Văn An');
  await page.getByLabel('Kế toán phụ trách CTV', { exact: true }).fill('Lê Minh Hà');
  await expect(page.getByRole('button', { name: 'Tải mẫu biên bản CTV đã chọn', exact: true })).toHaveCount(0);
  await page.screenshot({ path: '.private/blank-first-visit.png', fullPage: true });
  const ctvName = 'Mau_bien_ban_doi_soat_CTV.xlsx';
  const ctvPath = await downloadFile(ctvLink, ctvName, `.private/outputs/${ctvName}`);
  assert.deepEqual(await fs.readFile(ctvPath), await fs.readFile(`public/templates/${ctvName}`));
  await page.getByLabel('Ngày bắt đầu', { exact: true }).fill('2026-10-21');
  await page.getByLabel('Ngày kết thúc', { exact: true }).fill('2026-11-20');
  await page.getByLabel('Mẫu biên bản đối soát', { exact: true }).setInputFiles(ctvPath);
  await page.getByText('Đang kiểm tra cấu trúc và lưu mẫu…', { exact: true }).waitFor({ state: 'hidden' });
  await expect(page.getByRole('button', { name: 'Tải mẫu biên bản CTV đã chọn', exact: true })).toBeVisible();
  await page.getByLabel('Dữ liệu chiết khấu đại lý', { exact: true }).setInputFiles('.private/fixtures/source.xlsx');
  await expect(page.locator('.details-table tbody tr')).toHaveCount(8);
  await expect(page.locator('.main-shell:not([hidden]) .stat-primary')).toContainText('4.974.000');
  await page.getByLabel('Kế toán phụ trách CTV', { exact: true }).fill('');
  await expect(page.getByRole('button', { name: 'Xuất file .xlsx', exact: true })).toBeDisabled();
  await page.getByLabel('Kế toán phụ trách CTV', { exact: true }).fill('Lê Minh Hà');
  await page.getByLabel('Ngày lập giấy đề nghị thanh toán', { exact: true }).fill('2026-11-30');
  const ctvExport = await downloadFile(page.getByRole('button', { name: 'Xuất file .xlsx', exact: true }),
    'Bien_ban_doi_soat_CTV_2026-10-21_2026-11-20.xlsx', '.private/outputs/browser-blank-ctv-export.xlsx');
  const ctvBook = new ExcelJS.Workbook(); await ctvBook.xlsx.readFile(ctvExport);
  assert.equal(ctvBook.getWorksheet('Tổng_Hợp').getCell('N12').result, 4974000);
  assert.equal(ctvBook.getWorksheet('Tổng_Hợp').getCell('C2').value, 'Nguyễn Văn An');
  assert.equal(ctvBook.getWorksheet('dntt moi ').getCell('B9').value, 'Phòng kinh doanh');
  assert.equal(ctvBook.getWorksheet('dntt moi ').getCell('A40').value, 'Lê Minh Hà');
  assert.equal(ctvBook.getWorksheet('dntt moi ').getCell('A28').value, 'Vũ Chính Thuý');
  const chosenPath = await downloadFile(page.getByRole('button', { name: 'Tải mẫu biên bản CTV đã chọn', exact: true }), ctvName, '.private/outputs/blank-selected-copy.xlsx');
  assert.deepEqual(await fs.readFile(chosenPath), await fs.readFile(ctvPath));

  await page.getByRole('button', { name: 'Khách hàng chủ động', exact: true }).click();
  const section = page.locator('.proactive-page');
  await expect(section.getByLabel('Nhân viên kinh doanh chủ động', { exact: true })).toHaveValue('Nguyễn Văn An');
  await expect(section.getByLabel('Kế toán phụ trách chủ động', { exact: true })).toHaveValue('Lê Minh Hà');
  await section.getByLabel('Nhân viên kinh doanh chủ động', { exact: true }).fill('Trần Minh Bình');
  await section.getByLabel('Kế toán phụ trách chủ động', { exact: true }).fill('Nguyễn Thị Lan');
  await section.getByRole('button', { name: 'Lưu người lập và người ký', exact: true }).click();
  await expect(section.locator('.document-info-message[role="status"]')).toContainText('Đã lưu trên trình duyệt.');
  await section.getByText('Đang đọc mẫu chủ động đã lưu…', { exact: true }).waitFor({ state: 'hidden' });
  const proLink = section.getByRole('link', { name: 'Tải mẫu biên bản chủ động', exact: true });
  await expect(proLink).toBeVisible();
  await expect(section.getByRole('button', { name: 'Tải mẫu biên bản chủ động đã chọn', exact: true })).toHaveCount(0);
  const proName = 'Mau_bien_ban_doi_soat_Chu_dong.xlsx';
  const proPath = await downloadFile(proLink, proName, `.private/outputs/${proName}`);
  assert.deepEqual(await fs.readFile(proPath), await fs.readFile(`public/templates/${proName}`));
  await section.getByLabel('Ngày bắt đầu chủ động', { exact: true }).fill('2026-10-21');
  await section.getByLabel('Ngày kết thúc chủ động', { exact: true }).fill('2026-11-20');
  await section.getByLabel('Mẫu biên bản chủ động', { exact: true }).setInputFiles(proPath);
  await section.getByText('Đang kiểm tra và lưu mẫu chủ động…', { exact: true }).waitFor({ state: 'hidden' });
  await section.getByLabel('Thống kê doanh thu — chủ động', { exact: true }).setInputFiles('.private/fixtures/proactive-source.xlsx');
  await expect(section.locator('.proactive-table tbody tr')).toHaveCount(4);
  await expect(section.locator('.stat-primary')).toContainText('3.429.000');
  await section.getByRole('tab', { name: /^Đối chiếu mẫu/ }).click();
  await expect(section.locator('.data-panel')).toContainText('Mẫu trống không có hợp đồng cũ');
  await section.getByLabel('Ngày lập đề nghị chủ động', { exact: true }).fill('2026-11-30');
  const proExport = await downloadFile(section.getByRole('button', { name: 'Xuất file chủ động .xlsx', exact: true }),
    'Bien_ban_doi_soat_Chu_dong_2026-10-21_2026-11-20.xlsx', '.private/outputs/browser-blank-proactive-export.xlsx');
  const proBook = new ExcelJS.Workbook(); await proBook.xlsx.readFile(proExport);
  assert.equal(proBook.getWorksheet('Chi tiết - Chủ động').getCell('J7').result, 3429000);
  assert.equal(proBook.getWorksheet('Chi tiết - Chủ động').getCell('B1').value, 'NVKD: Trần Minh Bình');
  assert.equal(proBook.getWorksheet('DNTT - Chủ động').getCell('D27').result, 'Trần Minh Bình');
  assert.equal(proBook.getWorksheet('DNTT - Chủ động').getCell('A40').value, 'Nguyễn Thị Lan');
  assert.equal(proBook.getWorksheet('DNTT - Chủ động').getCell('C27').value, 'Nguyễn Hải Yến');
  assert.equal(proBook.getWorksheet('DNTT - Chủ động').getCell('C40').value, 'Nguyễn Hồng Nhung');
  assert.equal(proBook.getWorksheet('DNTT - Chủ động').getCell('D40').value, 'Nguyễn Mai Liên');
  assert.equal(proBook.getWorksheet('DNTT - Chủ động').getCell('B7').value, 'Phòng kinh doanh');
  await expect(section.locator('.draft-status strong')).toContainText('Đã lưu bản nháp');
  await page.reload();
  await page.getByText('Đang đọc thiết lập đã lưu…', { exact: true }).waitFor({ state: 'hidden' });
  await page.getByRole('button', { name: 'Lập biên bản', exact: true }).click();
  await expect(ctvLink).toBeVisible();
  await expect(page.getByLabel('Nhân viên kinh doanh CTV', { exact: true })).toHaveValue('Trần Minh Bình');
  await expect(page.getByLabel('Kế toán phụ trách CTV', { exact: true })).toHaveValue('Nguyễn Thị Lan');
  await page.setViewportSize({ width: 390, height: 844 });
  await page.screenshot({ path: '.private/blank-mobile.png', fullPage: true });
  assert.equal(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth), true);
  assert.deepEqual(errors, []);
  console.log('PASS: first-visit downloads, byte identity, blank upload/export in both modes, saved copy, reload and mobile');

  await page.setViewportSize({ width: 2000, height: 1100 });
  for (const [name, prefix] of [[ctvName, 'ctv'], [proName, 'proactive']]) {
    const dir = `.private/blank-quicklook/${name}.qlpreview`;
    const preview = await fs.readFile(`${dir}/Preview.html`, 'utf8');
    const sheets = [...preview.matchAll(/<div class="TabHeader">([^<]*)<\/div><a href="([^"]+)"/g)];
    for (let index = 0; index < sheets.length; index++) {
      await page.goto(pathToFileURL(`${process.cwd()}/${dir}/${sheets[index][2]}`).href);
      await page.locator('table').screenshot({ path: `.private/blank-${prefix}-sheet-${index}.png` });
      console.log(`Native Excel preview: ${prefix} / ${sheets[index][1].trim()}`);
    }
  }
} catch (error) {
  console.error(await page.locator('body').innerText().catch(() => ''));
  throw error;
} finally {
  await context.close(); await browser.close();
}
