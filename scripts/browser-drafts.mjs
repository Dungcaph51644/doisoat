import { chromium, expect } from '@playwright/test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import ExcelJS from 'exceljs';
import { readSource, reconcile } from '../src/lib/reconcile.js';
import { readProactiveSource, reconcileProactive } from '../src/lib/proactive.js';

const base = process.argv[2] || 'http://127.0.0.1:5181/';
const ctvData = reconcile(await readSource(await fs.readFile('.private/fixtures/source.xlsx')), '2026-10-21', '2026-11-20');
const proData = reconcileProactive(await readProactiveSource(await fs.readFile('.private/fixtures/proactive-source.xlsx')), '2026-10-21', '2026-11-20');
const browser = await chromium.launch({channel:'chrome',headless:true,args:['--no-proxy-server']});
const context = await browser.newContext({viewport:{width:1600,height:1100},acceptDownloads:true});
const page = await context.newPage(); page.setDefaultTimeout(120000);
const errors=[]; page.on('pageerror', error=>errors.push(error.message));
const ctv = page.locator('.main-shell:not(.proactive-page)'), pro = page.locator('.proactive-page');
const saved = async (section) => {
  await expect(section.locator('.draft-status strong')).toContainText('Đã lưu bản nháp');
};
const loadDone = async () => {
  await page.getByText('Đang đọc thiết lập đã lưu…',{exact:true}).waitFor({state:'hidden'});
  await pro.getByText('Đang đọc mẫu chủ động đã lưu…',{exact:true}).waitFor({state:'hidden'});
};
async function exportBook(button, path) {
  await expect(button).toBeEnabled({timeout:30000});
  const [file]=await Promise.all([page.waitForEvent('download'), button.click()]);
  await file.saveAs(path); const book=new ExcelJS.Workbook(); await book.xlsx.readFile(path); return book;
}
try {
  await page.goto(base); await loadDone();
  await page.getByLabel('Nhân viên kinh doanh CTV',{exact:true}).fill('TEST NHÂN VIÊN');
  await page.getByLabel('Kế toán phụ trách CTV',{exact:true}).fill('TEST KẾ TOÁN');
  await page.getByLabel('Ngày bắt đầu',{exact:true}).fill('2026-10-21');
  await page.getByLabel('Ngày kết thúc',{exact:true}).fill('2026-11-20');
  await page.getByLabel('Dữ liệu chiết khấu đại lý',{exact:true}).setInputFiles('.private/fixtures/source.xlsx');
  await expect(ctv.locator('.details-table tbody tr')).toHaveCount(8);
  await page.getByLabel('Mẫu biên bản đối soát',{exact:true}).setInputFiles('public/templates/Mau_bien_ban_doi_soat_CTV.xlsx');
  await page.getByText('Đang kiểm tra cấu trúc và lưu mẫu…',{exact:true}).waitFor({state:'hidden'});
  await ctv.getByLabel('Ngày lập giấy đề nghị thanh toán',{exact:true}).fill('2026-11-30');
  await ctv.locator('.details-table tbody input').first().uncheck();
  await ctv.getByRole('tab',{name:'Bị loại 2',exact:true}).click();
  await ctv.getByLabel('Tìm hợp đồng bị loại CTV',{exact:true}).fill('HUYEN');
  await expect(ctv.locator('.excluded-table tbody tr')).toHaveCount(1);
  await ctv.getByLabel('Nguồn bị loại CTV',{exact:true}).selectOption(JSON.stringify(ctvData.excluded[0].ctv));
  await ctv.getByLabel('Lý do loại CTV',{exact:true}).selectOption(ctvData.excluded[0].reasons[0]);
  await ctv.locator('.excluded-table thead input').check();
  await expect(ctv.locator('.selection-toolbar strong')).toContainText('8/10');
  await ctv.getByLabel('Nguồn bị loại CTV',{exact:true}).selectOption(JSON.stringify(''));
  await expect(ctv.locator('.excluded-table')).toContainText('Không có dòng phù hợp bộ lọc');
  await expect(ctv.locator('.excluded-table thead input')).toBeDisabled();
  await ctv.getByLabel('Nguồn bị loại CTV',{exact:true}).selectOption(JSON.stringify(ctvData.excluded[0].ctv));
  await saved(ctv); await page.reload(); await loadDone();
  console.log('Restored first CTV snapshot');
  await expect(ctv.locator('.draft-status')).toContainText('Đã khôi phục');
  await expect(ctv.getByLabel('Tìm hợp đồng bị loại CTV',{exact:true})).toHaveValue('HUYEN');
  await expect(ctv.locator('.excluded-table tbody input')).toBeChecked();
  await expect(ctv.getByLabel('Ngày lập giấy đề nghị thanh toán',{exact:true})).toHaveValue('2026-11-30');
  await expect(ctv.getByLabel('Nhân viên kinh doanh CTV',{exact:true})).toHaveValue('TEST NHÂN VIÊN');
  await ctv.getByRole('tab',{name:'Chi tiết hợp đồng 9',exact:true}).click();
  await expect(ctv.locator('.details-table tbody input').first()).not.toBeChecked();
  await ctv.getByLabel('Ngày kết thúc',{exact:true}).fill('2026-11-19');
  await expect(ctv.locator('.details-table tbody input').first()).toBeChecked();
  await ctv.getByLabel('Ngày kết thúc',{exact:true}).fill('2026-11-20');
  await expect(ctv.locator('.details-table tbody input').first()).not.toBeChecked();
  const expectedCTV = ctvData.total - ctvData.included[0].amount + ctvData.excluded[0].amount;
  const wb = await exportBook(ctv.getByRole('button',{name:'Xuất file .xlsx',exact:true}), '.private/outputs/draft-ctv-export.xlsx');
  assert.equal(wb.getWorksheet('Tổng_Hợp').getCell('N12').result, expectedCTV);
  const contracts=Array.from({length:8},(_,i)=>wb.getWorksheet('Tổng_Hợp').getCell(`E${i+4}`).value);
  assert.ok(contracts.includes(ctvData.excluded[0].contract)); assert.ok(!contracts.includes(ctvData.included[0].contract));
  for(let i=4;i<12;i++) assert.equal(wb.getWorksheet('Tổng_Hợp').getCell(`Q${i}`).value,null);
  console.log('PASS CTV draft: original source/template, date, profile, per-period choices, filters, excluded override and exported money');

  await page.getByRole('button',{name:'Khách hàng chủ động',exact:true}).click();
  await pro.getByLabel('Ngày bắt đầu chủ động',{exact:true}).fill('2026-10-21');
  await pro.getByLabel('Ngày kết thúc chủ động',{exact:true}).fill('2026-11-20');
  await pro.getByLabel('Thống kê doanh thu — chủ động',{exact:true}).setInputFiles('.private/fixtures/proactive-source.xlsx');
  await expect(pro.locator('.proactive-table tbody tr')).toHaveCount(4);
  await pro.getByLabel('Mẫu biên bản chủ động',{exact:true}).setInputFiles('public/templates/Mau_bien_ban_doi_soat_Chu_dong.xlsx');
  await pro.getByText('Đang kiểm tra và lưu mẫu chủ động…',{exact:true}).waitFor({state:'hidden'});
  await pro.locator('.proactive-table tbody input').first().uncheck();
  await pro.getByLabel('Số tài khoản chủ động',{exact:true}).fill('0000123456');
  await pro.getByLabel('Tên chủ tài khoản chủ động',{exact:true}).fill('TEST');
  await pro.getByLabel('Ngân hàng chủ động',{exact:true}).fill('TEST BANK');
  await pro.getByRole('tab',{name:'Bị loại 1',exact:true}).click();
  await pro.getByLabel('Tìm hợp đồng bị loại chủ động',{exact:true}).fill(proData.excluded[0].contract);
  await saved(pro); await page.reload(); await loadDone();
  await expect(pro).toBeVisible();
  await expect(pro.locator('.draft-status')).toContainText('Đã khôi phục');
  await expect(pro.getByLabel('Tìm hợp đồng bị loại chủ động',{exact:true})).toHaveValue(proData.excluded[0].contract);
  await expect(pro.getByLabel('Số tài khoản chủ động',{exact:true})).toHaveValue('0000123456');
  await pro.getByRole('tab',{name:'Chi tiết 4',exact:true}).click();
  await expect(pro.locator('.proactive-table tbody input').first()).not.toBeChecked();
  const pBook=await exportBook(pro.getByRole('button',{name:'Xuất file chủ động .xlsx',exact:true}),'.private/outputs/draft-proactive-export.xlsx');
  assert.equal(pBook.getWorksheet('Chi tiết - Chủ động').getCell('J6').result,proData.total-proData.included[0].amount);
  assert.match(pBook.getWorksheet('Chi tiết - Chủ động').getCell('L3').value,/0000123456/);
  console.log('PASS proactive draft: independent source, mode, choices, unsaved payment and Excel reopened');

  await page.getByRole('button',{name:'Lập biên bản',exact:true}).click();
  await ctv.getByRole('button',{name:'Bắt đầu phiên mới',exact:true}).click();
  await expect(ctv.locator('.draft-status')).toHaveCount(0);
  await page.reload(); await loadDone();
  await expect(ctv.locator('.details-table tbody tr')).toHaveCount(0);
  await page.getByRole('button',{name:'Khách hàng chủ động',exact:true}).click();
  await expect(pro.locator('.selection-toolbar strong')).toContainText('3/4');
  await page.getByRole('button',{name:'Lập biên bản',exact:true}).click();
  await ctv.getByLabel('Dữ liệu chiết khấu đại lý',{exact:true}).setInputFiles('.private/fixtures/source.xlsx');
  await expect(ctv.locator('.selection-toolbar strong')).toContainText('8/10');
  await saved(ctv);
  await page.evaluate(() => {
    globalThis.realDraftPut=IDBObjectStore.prototype.put;
    IDBObjectStore.prototype.put=function(...args) {
      if(args[1]==='ctv-draft') throw new DOMException('TEST: bộ nhớ đã đầy','QuotaExceededError');
      return globalThis.realDraftPut.apply(this,args);
    };
  });
  await ctv.locator('.details-table tbody input').first().uncheck();
  await expect(ctv.locator('.draft-status')).toContainText('Chưa lưu được bản nháp');
  await page.evaluate(() => { IDBObjectStore.prototype.put=globalThis.realDraftPut; });
  await ctv.getByRole('button',{name:'Lưu bản nháp ngay',exact:true}).click(); await saved(ctv);
  await page.reload(); await loadDone();
  await expect(ctv.locator('.selection-toolbar strong')).toContainText('7/10');
  console.log('PASS clear/replace/error: no deleted-draft resurrection, other module preserved, write error visible and retry durable');
  await saved(ctv);
  await page.evaluate(() => {
    globalThis.realDraftDelete=IDBObjectStore.prototype.delete;
    IDBObjectStore.prototype.delete=function(key) {
      if(key==='ctv-draft') throw new DOMException('TEST delete failed','UnknownError');
      return globalThis.realDraftDelete.call(this,key);
    };
  });
  await ctv.getByRole('button',{name:'Bắt đầu phiên mới',exact:true}).click();
  await expect(ctv.locator('.draft-status')).toContainText('Không xóa được bản nháp');
  await expect(ctv.locator('.selection-toolbar strong')).toContainText('7/10');
  await page.evaluate(() => { IDBObjectStore.prototype.delete=globalThis.realDraftDelete; });
  await ctv.getByRole('button',{name:'Lưu bản nháp ngay',exact:true}).click(); await saved(ctv);

  // Add enough excluded rows to verify filtering and selection across pages.
  const large=new ExcelJS.Workbook(); await large.xlsx.readFile('.private/fixtures/source.xlsx');
  const sheet=large.worksheets[0]; const headers=new Map(); sheet.getRow(1).eachCell((c,col)=>headers.set(c.text,col));
  for(let i=0;i<31;i++) {
    const values=sheet.getRow(3).values.slice();
    values[headers.get('Tên đại lý')]=`Nguồn thử ${i+1}\n0901234567`;
    values[headers.get('Số hợp đồng')]=`TEST-EXCLUDED-${i+1}`;
    sheet.addRow(values);
  }
  await large.xlsx.writeFile('.private/outputs/draft-many-excluded.xlsx');
  const generated=reconcile(await readSource(await fs.readFile('.private/outputs/draft-many-excluded.xlsx')),'2026-10-21','2026-11-20');
  assert.equal(generated.included.length,8); assert.equal(generated.excluded.length,33);
  assert.equal(generated.excluded.filter(r=>r.ctv.startsWith('Nguồn thử') && r.rate===0.4).length,31);
  await ctv.getByLabel('Dữ liệu chiết khấu đại lý',{exact:true}).setInputFiles('.private/outputs/draft-many-excluded.xlsx');
  await ctv.getByRole('tab',{name:'Bị loại 33',exact:true}).click();
  await expect(ctv.locator('.excluded-table tbody tr')).toHaveCount(20);
  await ctv.getByLabel('Trang bị loại sau CTV',{exact:true}).click();
  await expect(ctv.locator('.excluded-table tbody tr')).toHaveCount(13);
  await ctv.getByLabel('Tìm hợp đồng bị loại CTV',{exact:true}).fill('TEST-EXCLUDED');
  await expect(ctv.locator('.excluded-count')).toContainText('31/33');
  await ctv.locator('.excluded-table thead input').check();
  await expect(ctv.locator('.selection-toolbar strong')).toContainText('39/41');
  await ctv.getByRole('button',{name:'Xóa bộ lọc',exact:true}).click();
  await expect(ctv.locator('.selection-toolbar strong')).toContainText('39/41');
  await saved(ctv);
  await ctv.locator('.data-panel').screenshot({path:'.private/drafts-filters-desktop.png'});
  await ctv.locator('.draft-status').screenshot({path:'.private/drafts-status.png'});
  await page.setViewportSize({width:390,height:844});
  assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),true);
  await ctv.locator('.data-panel').screenshot({path:'.private/drafts-filters-mobile.png'});
  assert.deepEqual(errors,[]);
  console.log('PASS excluded filters: accent folding, combined filters, empty result, 20-row pages, filtered selection across pages, desktop/mobile');
} catch(error) {
  console.error(await page.locator('body').innerText().catch(()=>'')); throw error;
} finally {await context.close();await browser.close();}
