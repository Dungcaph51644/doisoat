import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import ExcelJS from "exceljs";
import {
  readProactiveSource,
  reconcileProactive,
  compareProactiveTemplate,
  PROACTIVE_COLUMNS,
} from "../src/lib/proactive.js";
import {
  inspectProactiveTemplate,
  exportProactiveWorkbook,
} from "../src/lib/proactive-export.js";

const fixture = await fs
  .readFile(".private/fixtures/proactive-template.xlsx")
  .catch(() => null);
const sourceFixture = await fs
  .readFile(".private/fixtures/proactive-source.xlsx")
  .catch(() => null);
const record = (patch = {}) => ({
  source: "Chủ động\n",
  customer: "Khách hàng",
  tax: "0012345678",
  contract: "00001",
  package: "Gold",
  actual: 1000000,
  integration: 0,
  design: 0,
  rate: "15%",
  amount: 150000,
  paidAt: "2026/10/21 00:00:00",
  ...patch,
});
async function bytes(records, order = Object.keys(PROACTIVE_COLUMNS)) {
  const wb = new ExcelJS.Workbook(),
    s = wb.addWorksheet("Nguồn");
  s.addRow(order.map((k) => PROACTIVE_COLUMNS[k]));
  for (const r of records) s.addRow(order.map((k) => r[k] ?? ""));
  return wb.xlsx.writeBuffer();
}
test("chủ động đọc đúng cột hoa hồng KH khi đổi thứ tự; giữ mã văn bản", async () => {
  const input = await readProactiveSource(
    await bytes([record()], Object.keys(PROACTIVE_COLUMNS).reverse()),
  );
  const result = reconcileProactive(input, "2026-10-21", "2026-11-20");
  assert.equal(result.total, 150000);
  assert.equal(result.revenueTotal, 1000000);
  assert.equal(result.included[0].tax, "0012345678");
  assert.equal(result.included[0].contract, "00001");
  assert.equal(input.mapping.source.col, "M");
});
test("chủ động lọc đúng nguồn và ngày thanh toán hai biên; không kế thừa quy tắc loại đại lý 40%", async () => {
  const input = await readProactiveSource(
    await bytes([
      record(),
      record({
        contract: "00002",
        paidAt: "2026/11/20 23:59:59",
        rate: "40%",
        amount: 400000,
      }),
      record({ contract: "00003", source: "Đại lý" }),
      record({ contract: "00004", paidAt: "2026/10/20 23:59:59" }),
      ...["0%", "", "%", "bad"].map((rate, i) =>
        record({ contract: `EX${i}`, rate }),
      ),
    ]),
  );
  const r = reconcileProactive(input, "2026-10-21", "2026-11-20");
  assert.equal(r.included.length, 2);
  assert.equal(r.total, 550000);
  assert.equal(r.excluded.length, 6);
  assert.throws(() => reconcileProactive(input, "", "2026-11-20"), /hợp lệ/);
  assert.throws(
    () => reconcileProactive(input, "2026-11-21", "2026-11-20"),
    /Ngày bắt đầu/,
  );
});
test("giữ dòng trùng, cảnh báo thiếu/sai tiền, trừ đúng phí và không tính lại số tiền nguồn", async () => {
  const input = await readProactiveSource(
    await bytes([
      record({ integration: 100000, design: 200000, amount: 77777 }),
      record({ amount: "" }),
      record({ contract: "00003", actual: "" }),
    ]),
  );
  const r = reconcileProactive(input, "2026-10-21", "2026-11-20");
  assert.equal(r.included.length, 3);
  assert.equal(r.included[0].revenue, 700000);
  assert.equal(r.included[0].amount, 77777);
  assert.ok(r.included[0].warnings.some((w) => w.includes("Nghi trùng")));
  assert.ok(r.included[0].warnings.some((w) => w.includes("khác doanh thu")));
  assert.equal(r.invalidRows.length, 2);
});
test(
  "file thật chủ động khớp 4 hợp đồng, loại 0%, nguồn là chuẩn khi khác mẫu",
  { skip: !fixture || !sourceFixture },
  async () => {
    const source = await readProactiveSource(sourceFixture),
      template = await inspectProactiveTemplate(fixture);
    const r = reconcileProactive(source, "2026-10-21", "2026-11-20");
    assert.equal(r.included.length, 4);
    assert.equal(r.total, 3429000);
    assert.equal(r.revenueTotal, 22860000);
    assert.equal(source.mapping.rate.col, "X");
    assert.equal(source.mapping.amount.col, "Y");
    assert.equal(source.mapping.paidAt.col, "V");
    assert.equal(r.excluded[0].contract, "041126SDS-THBNK/2026");
    const diff = compareProactiveTemplate(r, template);
    assert.equal(template.total, 3540000);
    assert.equal(diff.difference, -111000);
    assert.equal(diff.onlyInSource[0].amount, 69000);
    assert.equal(diff.onlyInTemplate[0].amount, 180000);
    assert.equal(template.templatePayment.account, "2300131082003");
    assert.equal(template.templatePayment.holder, "HOANG THI NHAT LE");
  },
);
test(
  "xuất chủ động 1/4/9 hợp đồng: dòng tổng, merge tài khoản, công thức số/chữ và thông tin mẫu cũ được thay đúng",
  { skip: !fixture || !sourceFixture },
  async () => {
    const source = await readProactiveSource(sourceFixture),
      base = source.records[0];
    for (const count of [1, 4, 9]) {
      const records = Array.from({ length: count }, (_, i) => ({
        ...base,
        sourceRow: i + 2,
        contract: `00${i}`,
        actual: 1000000,
        revenue: 1000000,
        rate: 0.15,
        amount: 150000,
      }));
      const r = reconcileProactive({ records }, "2026-10-21", "2026-11-20");
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(
        await exportProactiveWorkbook(
          fixture,
          r,
          { holder: "TEST", account: "000123", bank: "BANK" },
          "2026-11-28",
        ),
      );
      const s = wb.getWorksheet("Chi tiết - Chủ động"),
        d = wb.getWorksheet("DNTT - Chủ động");
      assert.equal(wb.worksheets.length, 2);
      assert.equal(s.getCell(`J${count + 3}`).result, count * 150000);
      assert.equal(s.getCell(`H${count + 3}`).result, count * 1000000);
      assert.equal(s.getCell(`J${count + 3}`).formula, `SUM(J3:J${count + 2})`);
      assert.equal(s.getCell("D3").value, base.tax);
      assert.equal(s.getCell("E3").value, "000");
      assert.equal(
        s.getCell("L3").value,
        "STK: 000123\nChủ tài khoản: TEST\nNgân hàng: BANK",
      );
      if (count > 1)
        assert.equal(s.getCell(`L${count + 2}`).master.address, "L3");
      else assert.equal(s.getCell("L3").isMerged, false);
      assert.equal(
        d.getCell("B9").formula,
        `'Chi tiết - Chủ động'!J${count + 3}`,
      );
      assert.equal(d.getCell("B9").result, count * 150000);
      assert.equal(
        d.getCell("C15").result,
        "TT hoa hồng chủ động kỳ 21/10/2026–20/11/2026",
      );
      assert.equal(d.getCell("D16").result, count * 150000);
      assert.equal(d.getCell("B30").result, d.getCell("B10").value);
      assert.match(d.getCell("A13").value, /000123/);
      assert.equal(d.getCell("D27").result, "Chu Anh Dũng");
      assert.equal(s.pageSetup.printArea, `A1:N${count + 3}`);
      assert.equal(d.pageSetup.printArea, "A1:D40");
      for (const row of s.getRows(3, count))
        row.eachCell(c => { if (c.formula) assert.ok(!c.formula.includes("#REF!")); });
    }
  },
);
test(
  "chủ động chặn file sai, thiếu tiêu đề, ngày giấy đề nghị và dữ liệu tài chính chưa đủ",
  { skip: !fixture },
  async () => {
    await assert.rejects(
      inspectProactiveTemplate(await bytes([record()])),
      /Mẫu chủ động cần/,
    );
    await assert.rejects(
      readProactiveSource(
        await bytes(
          [record()],
          Object.keys(PROACTIVE_COLUMNS).filter((k) => k !== "amount"),
        ),
      ),
      /thiếu cột/,
    );
    const invalid = reconcileProactive(
      await readProactiveSource(await bytes([record({ amount: "" })])),
      "2026-10-21",
      "2026-11-20",
    );
    await assert.rejects(
      exportProactiveWorkbook(fixture, invalid, {}, "2026-11-28"),
      /thiếu hoặc sai/,
    );
    const valid = reconcileProactive(
      await readProactiveSource(await bytes([record()])),
      "2026-10-21",
      "2026-11-20",
    );
    await assert.rejects(
      exportProactiveWorkbook(fixture, valid, {}, "2026-02-31"),
      /Ngày lập/,
    );
    await assert.rejects(
      exportProactiveWorkbook(
        fixture,
        { ...valid, included: [] },
        {},
        "2026-11-28",
      ),
      /Không có hợp đồng/,
    );
  },
);
