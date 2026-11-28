import fs from 'node:fs/promises';
import assert from 'node:assert/strict';
import { chromium } from '@playwright/test';
import { pathToFileURL } from 'node:url';
const dir = '.private/quicklook-proactive/Bien_ban_doi_soat_Chu_dong_2026-10-21_2026-11-20.xlsx.qlpreview';
const preview = await fs.readFile(`${dir}/Preview.html`,'utf8');
const files = new Map([...preview.matchAll(/<div class="TabHeader">([^<]*)<\/div><a href="([^"]+)"/g)].map(m => [m[1].trim(),m[2]]));
const browser = await chromium.launch({channel:'chrome',headless:true});
try {
  const page = await browser.newPage({viewport:{width:2000,height:1100}});
  for (const [label, name] of [['Chi tiết - Chủ động','details'],['DNTT - Chủ động','request']]) {
    assert.ok(files.has(label));
    await page.goto(pathToFileURL(`${process.cwd()}/${dir}/${files.get(label)}`).href,{waitUntil:'domcontentloaded'});
    const text = await page.locator('body').innerText(); assert.match(text,/3\.429\.000/);
    if(name==='details') { assert.match(text,/22\.860\.000/); assert.match(text,/0500555698/); assert.equal(await page.locator('td[rowspan="4"]').count(),1); }
    else { assert.match(text,/Ba triệu bốn trăm hai mươi chín nghìn đồng/); assert.match(text,/TT hoa hồng chủ động kỳ/); }
    await page.locator('table').screenshot({path:`.private/proactive-${name}.png`});
    console.log(`Native Excel preview ${label}: PASS`);
  }
} finally {await browser.close();}
