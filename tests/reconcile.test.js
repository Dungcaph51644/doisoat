import test from "node:test";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";
import {
  readSource,
  reconcile,
  parseDate,
  rateOf,
  moneyOf,
  ctvKey,
  paymentWarnings,
  SOURCE_COLUMNS,
} from "../src/lib/reconcile.js";
import { moneyInWords } from "../src/lib/vietnamese.js";

const labels = Object.values(SOURCE_COLUMNS);
const record = (patch = {}) => ({
  ctv: "Nguyễn An\n0901234567",
  customer: "Khách hàng",
  tax: "0012345678",
  contract: "0001",
  rate: "30%",
  amount: 300000,
  paidAt: "2026/10/21 00:00:00",
  ...patch,
});
async function sourceBytes(
  records,
  order = Object.keys(SOURCE_COLUMNS),
  extra = [],
) {
  const wb = new ExcelJS.Workbook();
  const s = wb.addWorksheet("Nguồn");
  s.addRow(["Tiêu đề báo cáo"]);
  s.addRow(order.map((k) => SOURCE_COLUMNS[k]));
  for (const r of records) s.addRow(order.map((k) => r[k] ?? ""));
  for (const r of extra) s.addRow(r);
  return wb.xlsx.writeBuffer();
}
test("ngày có giờ, ngày Việt Nam, Excel 1900/1904 và ngày không hợp lệ", () => {
  assert.equal(parseDate("2026/11/20 23:59:59"), "2026-11-20");
  assert.equal(parseDate("21/10/2026"), "2026-10-21");
  assert.equal(parseDate("31/02/2026"), null);
  assert.equal(parseDate("2026-13-01"), null);
  assert.equal(parseDate("foo"), null);
  assert.equal(parseDate(""), null);
  assert.equal(parseDate(46308), "2026-10-13");
  assert.equal(parseDate(1), "1900-01-01");
  assert.equal(parseDate(60), null);
  assert.equal(parseDate(1, true), "1904-01-02");
});
test("phân tích hoa hồng và tiền không lấy số mơ hồ", () => {
  for (const s of [0.4, 40, "40%", "40 %", "40,0%"])
    assert.equal(rateOf(s), 0.4);
  for (const s of ["", "%", "  % ", "0%", 0]) assert.equal(rateOf(s), 0);
  assert.equal(rateOf("30%"), 0.3);
  assert.equal(rateOf("không rõ"), null);
  assert.equal(moneyOf("4.974.000"), 4974000);
  assert.equal(moneyOf("4,974,000 VND"), 4974000);
  assert.equal(moneyOf("4.974,00"), null);
  assert.equal(moneyOf(""), null);
  assert.equal(moneyOf(0), 0);
});
test("lọc hai biên bao gồm mọi giờ; loại đúng 0, trống, %, 40; không lọc theo thực nhận", async () => {
  const rows = [
    record(),
    record({ contract: "0002", paidAt: "2026/11/20 23:59:59", amount: 500000 }),
    record({ contract: "0003", paidAt: "2026/10/20 23:59:59" }),
    record({ contract: "0004", paidAt: "2026/11/21 00:00:00" }),
    ...["40%", "0%", "", "%", "bad"].map((rate, i) =>
      record({ contract: `EX${i}`, rate }),
    ),
  ];
  const data = await readSource(await sourceBytes(rows));
  const r = reconcile(data, "2026-10-21", "2026-11-20");
  assert.equal(r.included.length, 2);
  assert.equal(r.total, 800000);
  assert.equal(r.excluded.length, 7);
  assert.equal(r.included[0].tax, "0012345678");
  assert.equal(r.included[0].contract, "0001");
  assert.throws(
    () => reconcile(data, "2026-11-20", "2026-10-21"),
    /Ngày bắt đầu/,
  );
  assert.throws(() => reconcile(data, "", "2026-11-20"), /hợp lệ/);
});
test("ánh xạ theo tên cột khi đổi thứ tự; bỏ dòng tổng; không dùng cột thực nhận", async () => {
  const order = Object.keys(SOURCE_COLUMNS).reverse();
  const data = await readSource(
    await sourceBytes([record({ amount: 1000 })], order, [
      ["Tổng tiền toàn bộ"],
    ]),
  );
  assert.equal(data.records.length, 1);
  assert.equal(data.records[0].amount, 1000);
  assert.equal(data.mapping.paidAt.col, "A");
  assert.equal(data.mapping.ctv.col, "L");
  const bad = new ExcelJS.Workbook();
  const sheet = bad.addWorksheet("Nguồn");
  sheet.addRow(labels.filter((v) => v !== "Chiết khấu đại lý"));
  await assert.rejects(
    readSource(await bad.xlsx.writeBuffer()),
    /thiếu cột: Chiết khấu đại lý/,
  );
});
test("không xóa nghi trùng; thiếu CTV, số tiền không được lặng lẽ mặc định", async () => {
  const data = await readSource(
    await sourceBytes([
      record(),
      record(),
      record({ ctv: "", contract: "0003", amount: "" }),
      record({ ctv: "", contract: "0004" }),
    ]),
  );
  const r = reconcile(data, "2026-10-21", "2026-11-20");
  assert.equal(r.included.length, 4);
  assert.equal(r.groups.length, 3);
  assert.equal(r.invalidAmounts.length, 1);
  assert.ok(r.included[0].warnings.some((w) => w.includes("Nghi trùng")));
  assert.ok(r.included[2].warnings.some((w) => w.includes("Thiếu tên đại lý")));
});
test("gộp cùng CTV ổn định, không gộp cùng tên khác điện thoại", async () => {
  const data = await readSource(
    await sourceBytes([
      record(),
      record({ contract: "0002", ctv: "Nguyễn An\n0909876543" }),
      record({ contract: "0003", ctv: "  Nguyễn An  \n0901234567 " }),
    ]),
  );
  const r = reconcile(data, "2026-10-21", "2026-11-20");
  assert.equal(r.groups.length, 2);
  assert.deepEqual(
    r.included.map((v) => v.contract),
    ["0001", "0003", "0002"],
  );
  assert.equal(ctvKey("An\n0901234567"), ctvKey(" An \n 0901234567 "));
  assert.equal(paymentWarnings(r.groups, {}).length, 2);
  assert.equal(
    paymentWarnings(r.groups, {
      [r.groups[0].key]: { holder: "AN", account: "00123", bank: "Bank" },
    }).length,
    1,
  );
});
test("đọc số tiền bằng chữ, gồm chữ số giữa các nhóm", () => {
  assert.equal(
    moneyInWords(4974000),
    "Bốn triệu chín trăm bảy mươi bốn nghìn đồng",
  );
  assert.equal(moneyInWords(1005000), "Một triệu không trăm lẻ năm nghìn đồng");
  assert.equal(moneyInWords(21), "Hai mươi mốt đồng");
  assert.equal(moneyInWords(15), "Mười lăm đồng");
  assert.equal(moneyInWords(0), "Không đồng");
  assert.equal(moneyInWords(-5000), "Âm năm nghìn đồng");
});
test("file hỏng và tiêu đề trùng được từ chối rõ ràng", async () => {
  await assert.rejects(
    readSource(new Uint8Array([1, 2])),
    /Không đọc được file/,
  );
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet("Nguồn").addRow([...labels, "Chiết khấu đại lý"]);
  await assert.rejects(
    readSource(await wb.xlsx.writeBuffer()),
    /Trùng tên cột/,
  );
});
