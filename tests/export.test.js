import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import ExcelJS from "exceljs";
import { readSource, reconcile } from "../src/lib/reconcile.js";
import { exportWorkbook, inspectTemplate } from "../src/lib/export.js";
import {
  all,
  address,
  openWorkbook,
  rowsOf,
  first,
  xml,
} from "../src/lib/ooxml.js";
const fixture = await fs
  .readFile(".private/fixtures/template.xlsx")
  .catch(() => null);
const source = await fs
  .readFile(".private/fixtures/source.xlsx")
  .catch(() => null);
function noOverlappingMerges(sheet) {
  const ranges = all(sheet, "mergeCell").map((n) =>
    n.getAttribute("ref").split(":").map(address),
  );
  for (const [i, [a, b]] of ranges.entries())
    for (const [c, d] of ranges.slice(i + 1)) {
      const overlap =
        a.col <= d.col && b.col >= c.col && a.row <= d.row && b.row >= c.row;
      assert.equal(
        overlap,
        false,
        `Overlapping merges ${a.col}${a.row}:${b.col}${b.row}`,
      );
    }
}
test(
  "file thật: mở bằng ExcelJS độc lập, kiểm tra giá trị, công thức, merge và tài khoản trống",
  { skip: !fixture || !source },
  async () => {
    const result = reconcile(
      await readSource(source),
      "2026-10-21",
      "2026-11-20",
    );
    const data = await exportWorkbook(fixture, result, {}, "2026-11-21");
    const excel = new ExcelJS.Workbook();
    await excel.xlsx.load(data);
    const s = excel.getWorksheet("Tổng_Hợp"),
      h = excel.getWorksheet("HTT"),
      d = excel.getWorksheet("dntt moi ");
    assert.equal(excel.worksheets.length, 8);
    assert.equal(s.getCell("N12").result, 4974000);
    assert.equal(s.getCell("R12").result, 4974000);
    assert.equal(s.getCell("N12").formula, "SUM(N4:N11)");
    assert.equal(s.getCell("L4").result, 1900000);
    assert.equal(s.getCell("L4").formula, "H4-SUM(I4,J4,K4)");
    assert.equal(s.getCell("L12").result, 16580000);
    assert.equal(s.getCell("L12").formula, "SUM(L4:L11)");
    assert.equal(s.getCell("D4").value, "036177021626");
    assert.equal(typeof s.getCell("E4").value, "string");
    assert.equal(s.getCell("B9").master.address, "B4");
    assert.equal(s.getCell("B10").isMerged, false);
    assert.equal(h.getCell("C3").result, 2214000);
    assert.equal(h.getCell("C4").result, 1800000);
    assert.equal(h.getCell("C5").result, 960000);
    assert.equal(h.getCell("C6").result, 4974000);
    assert.equal(h.getCell("E3").value, null);
    assert.equal(
      d.getCell("C17").value,
      "TT hoa hồng CTV kỳ 21/10/2026–20/11/2026",
    );
    assert.equal(d.getCell("D17").formula, "'HTT'!C6");
    assert.equal(d.getCell("D17").result, 4974000);
    assert.equal(d.getCell("D18").result, 4974000);
    assert.equal(d.getCell("A18").value, "Tổng cộng");
    assert.equal(d.getCell("B11").result, 4974000);
    assert.equal(
      d.getCell("B12").value,
      "Bốn triệu chín trăm bảy mươi bốn nghìn đồng",
    );
    assert.equal(d.getCell("D28").value, "Chu Anh Dũng");
    assert.equal(s.pageSetup.printArea, "A1:R12");
    assert.equal(h.pageSetup.printArea, "A1:K6");
    assert.equal(d.pageSetup.printArea, "A1:E41");
    assert.equal(
      s.getCell("P4").value.toISOString().slice(0, 10),
      "2026-11-12",
    );
  },
);
test(
  "thay đổi số hợp đồng/CTV: doanh thu và HTT đúng; ĐNTT luôn một dòng, chữ ký giữ nguyên",
  { skip: !fixture || !source },
  async () => {
    const original = reconcile(
      await readSource(source),
      "2026-10-21",
      "2026-11-20",
    );
    for (const [count, groupCount] of [
      [1, 1],
      [7, 1],
      [8, 3],
      [24, 12],
    ]) {
      const records = Array.from({ length: count }, (_, i) => ({
        ...original.included[0],
        sourceRow: i + 2,
        ctv: `CTV ${i % groupCount}\n0901234567`,
        key: `CTV${i % groupCount}`,
        contract: `00${i}`,
        amount: 123456,
      }));
      const result = reconcile({ records }, original.start, original.end);
      const p = {
        [result.groups[0].key]: {
          holder: "TEST HOLDER",
          account: "0001234567",
          bank: "TEST BANK",
        },
      };
      const bytes = await exportWorkbook(fixture, result, p, "2026-11-21");
      const wb = await openWorkbook(bytes);
      const summary = await wb.read("xl/worksheets/sheet3.xml"),
        htt = await wb.read("xl/worksheets/sheet4.xml"),
        request = await wb.read("xl/worksheets/sheet5.xml");
      const rows = rowsOf(summary, wb);
      const total = rows.find((r) => r.number === count + 4);
      assert.equal(total.cells.N.value, count * 123456);
      assert.equal(total.cells.N.formula, `SUM(N4:N${count + 3})`);
      assert.equal(total.cells.L.value, count * original.included[0].actual);
      const details = rows.filter((r) => r.number >= 4 && r.number < count + 4);
      assert.deepEqual(
        details.map((r) => r.cells.E.text),
        result.included.map((r) => r.contract),
      );
      const req = rowsOf(request, wb);
      assert.equal(
        req.find((r) => r.number === 17).cells.D.value,
        count * 123456,
      );
      assert.equal(
        req.find((r) => r.number === 17).cells.D.formula,
        `'HTT'!C${3 + groupCount}`,
      );
      assert.equal(
        req.find((r) => r.number === 17).cells.C.text,
        "TT hoa hồng CTV kỳ 21/10/2026–20/11/2026",
      );
      assert.equal(req.find((r) => r.number === 18).cells.A.text, "Tổng cộng");
      assert.equal(
        req.find((r) => r.number === 18).cells.D.value,
        count * 123456,
      );
      assert.equal(
        req.find((r) => r.number === 28).cells.D.text,
        "Chu Anh Dũng",
      );
      assert.equal(
        rowsOf(htt, wb).find((r) => r.number === 3).cells.E.text,
        "0001234567\nTEST HOLDER\nTEST BANK",
      );
      noOverlappingMerges(summary);
      noOverlappingMerges(request);
      noOverlappingMerges(htt);
      const independent = new ExcelJS.Workbook();
      await independent.xlsx.load(bytes);
      assert.equal(
        independent.getWorksheet("Tổng_Hợp").getCell(`R${count + 4}`).result,
        count * 123456,
      );
    }
  },
);
test(
  "doanh thu trừ phí, giữ số 0 và ô thiếu; chiết khấu gốc không bị tính lại",
  { skip: !fixture || !source },
  async () => {
    const original = reconcile(
      await readSource(source),
      "2026-10-21",
      "2026-11-20",
    );
    const base = original.included[0];
    const records = [
      {
        ...base,
        contract: "TEST-FEES",
        actual: 1900000,
        integration: 100000,
        design: 200000,
      },
      { ...base, contract: "TEST-ZERO", actual: 0, integration: 0, design: 0 },
      {
        ...base,
        contract: "TEST-MISSING",
        actual: null,
        integration: 0,
        design: 0,
      },
    ];
    const result = reconcile({ records }, original.start, original.end);
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await exportWorkbook(fixture, result, {}, "2026-11-21"));
    const sheet = wb.getWorksheet("Tổng_Hợp");
    assert.equal(sheet.getCell("L4").result, 1600000);
    assert.equal(sheet.getCell("L5").result, 0);
    assert.equal(sheet.getCell("L6").value, null);
    assert.equal(sheet.getCell("L7").result, 1600000);
    assert.equal(sheet.getCell("N4").value, base.amount);
    assert.equal(sheet.getCell("R4").result, base.amount);
  },
);
test(
  "mẫu không phù hợp, dữ liệu rỗng, số tiền thiếu và ngày ĐNTT không hợp lệ đều chặn xuất",
  { skip: !fixture || !source },
  async () => {
    await assert.rejects(inspectTemplate(source), /Mẫu cần sheet/);
    const result = reconcile(
      await readSource(source),
      "2026-10-21",
      "2026-11-20",
    );
    await assert.rejects(
      exportWorkbook(fixture, { ...result, included: [] }, {}, "2026-11-21"),
      /Không có hợp đồng/,
    );
    await assert.rejects(
      exportWorkbook(
        fixture,
        { ...result, invalidAmounts: [{}] },
        {},
        "2026-11-21",
      ),
      /chiết khấu không hợp lệ/,
    );
    await assert.rejects(
      exportWorkbook(fixture, result, {}, "2026-02-31"),
      /Ngày lập/,
    );
  },
);
