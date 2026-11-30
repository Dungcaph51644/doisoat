import { openWorkbook, rowsOf, normalize, headerMap } from "./ooxml.js";
import { parseDate, rateOf, moneyOf } from "./reconcile.js";

export const PROACTIVE_COLUMNS = {
  source: "Thông tin nguồn",
  customer: "Tên khách hàng",
  tax: "MST",
  contract: "Số hợp đồng",
  package: "Gói dịch vụ",
  actual: "Giá trị thực hợp đồng",
  integration: "Phí tích hợp phần mềm",
  design: "Phí thiết kế mẫu hóa đơn",
  rate: "Hoa hồng khách hàng",
  amount: "Chiết khấu khách hàng",
  paidAt: "Ngày khách hàng thanh toán hợp đồng",
  staff: "Người chăm sóc",
  paymentStatus: "Khách hàng thanh toán hợp đồng",
};
const required = [
  "source",
  "customer",
  "tax",
  "contract",
  "actual",
  "rate",
  "amount",
  "paidAt",
];

export async function readProactiveSource(bytes) {
  const wb = await openWorkbook(bytes),
    candidates = [];
  for (const sheet of wb.sheets.filter((s) => !s.hidden)) {
    const rows = rowsOf(await wb.read(sheet.path), wb);
    for (const row of rows.filter(
      (r) =>
        r.number <= 50 &&
        Object.values(r.cells).some(
          (c) => normalize(c.text) === "hoa hồng khách hàng",
        ),
    )) {
      const map = headerMap(row);
      const missing = required.filter(
        (k) => !map.has(normalize(PROACTIVE_COLUMNS[k])),
      );
      if (missing.length)
        throw new Error(
          `Sheet “${sheet.name}” thiếu cột: ${missing.map((k) => PROACTIVE_COLUMNS[k]).join(", ")}.`,
        );
      candidates.push({ sheet, rows, header: row.number, map });
    }
  }
  if (candidates.length !== 1)
    throw new Error(
      candidates.length
        ? "File có nhiều bảng thống kê doanh thu phù hợp. Vui lòng chỉ giữ một bảng nguồn."
        : "Không tìm thấy bảng “Thống kê doanh thu” có cột “Hoa hồng khách hàng”. Không dùng file chiết khấu đại lý cho mục này.",
    );
  const { sheet, rows, header, map } = candidates[0];
  const mapping = Object.fromEntries(
    Object.entries(PROACTIVE_COLUMNS).map(([key, label]) => [
      key,
      { label, col: map.get(normalize(label)) || "" },
    ]),
  );
  const records = [];
  for (const row of rows.filter((r) => r.number > header)) {
    const get = (key) => row.cells[mapping[key].col] || { value: "", text: "" };
    if (
      !get("contract").text.trim() &&
      Object.values(row.cells).some((c) =>
        /^tổng (tiền|cộng)/i.test(c.text.trim()),
      )
    )
      continue;
    if (
      !["source", "customer", "tax", "contract", "paidAt"].some((k) =>
        get(k).text.trim(),
      )
    )
      continue;
    const r = {
      sourceRow: row.number,
      sourceSheet: sheet.name,
      warnings: [],
      financialErrors: [],
    };
    for (const k of Object.keys(PROACTIVE_COLUMNS)) r[k] = get(k).text.trim();
    r.rawDate = r.paidAt;
    r.rawRate = r.rate;
    r.paidAt = parseDate(get("paidAt").value, wb.date1904);
    r.rate = rateOf(get("rate").value);
    for (const k of ["actual", "integration", "design", "amount"]) {
      r[k] = moneyOf(get(k).value);
      if (
        r[k] === null &&
        (["actual", "amount"].includes(k) || get(k).text.trim())
      )
        r.financialErrors.push(
          `${PROACTIVE_COLUMNS[k]} bị trống hoặc không phải số tiền VND nguyên hợp lệ`,
        );
    }
    r.revenue =
      r.actual === null
        ? null
        : r.actual - (r.integration ?? 0) - (r.design ?? 0);
    for (const k of ["customer", "tax", "contract", "source"])
      if (!r[k]) r.warnings.push(`Thiếu ${PROACTIVE_COLUMNS[k].toLowerCase()}`);
    for (const k of ["tax", "contract"])
      if (get(k).numeric)
        r.warnings.push(
          `${PROACTIVE_COLUMNS[k]} lưu dạng số trong nguồn; cần kiểm tra số 0 đầu`,
        );
    if (!r.paidAt)
      r.warnings.push(
        "Ngày khách hàng thanh toán hợp đồng bị trống hoặc không hợp lệ",
      );
    r.warnings.push(...r.financialErrors);
    if (r.amount < 0 || r.revenue < 0)
      r.warnings.push("Số tiền âm; cần kiểm tra");
    if (
      r.rate > 0 &&
      r.amount !== null &&
      r.revenue !== null &&
      Math.abs(Math.round(r.revenue * r.rate) - r.amount) > 1
    )
      r.warnings.push(
        "Chiết khấu khách hàng khác doanh thu tính hoa hồng × tỷ lệ. Vẫn lấy nguyên tiền từ cột Chiết khấu khách hàng",
      );
    records.push(r);
  }
  const byContract = new Map();
  for (const r of records)
    if (r.contract) {
      const key = normalize(r.contract);
      if (!byContract.has(key)) byContract.set(key, []);
      byContract.get(key).push(r);
    }
  for (const group of byContract.values())
    if (group.length > 1)
      for (const r of group)
        r.warnings.push(
          `Nghi trùng số hợp đồng với dòng ${group
            .filter((x) => x !== r)
            .map((x) => x.sourceRow)
            .join(", ")}; vẫn giữ dòng`,
        );
  return { records, mapping, sheet: sheet.name, headerRow: header };
}
export function reconcileProactive(source, start, end) {
  if (!parseDate(start) || !parseDate(end))
    throw new Error("Vui lòng chọn ngày bắt đầu và kết thúc hợp lệ.");
  if (start > end)
    throw new Error("Ngày bắt đầu phải trước hoặc trùng ngày kết thúc.");
  const included = [],
    excluded = [];
  for (const r of source.records) {
    const reasons = [];
    if (normalize(r.source) !== "chủ động")
      reasons.push(
        r.source
          ? "Nguồn khách hàng không phải “Chủ động”"
          : "Thiếu thông tin nguồn",
      );
    if (!r.paidAt) reasons.push("Ngày thanh toán không hợp lệ hoặc bị trống");
    else if (r.paidAt < start || r.paidAt > end)
      reasons.push("Ngoài kỳ đối soát");
    if (r.rate === null) reasons.push("Hoa hồng khách hàng không hợp lệ");
    else if (r.rate === 0)
      reasons.push("Hoa hồng khách hàng 0%, trống hoặc chỉ ghi “%”");
    if (reasons.length) excluded.push({ ...r, reasons });
    else included.push(r);
  }
  const total = included.reduce((s, r) => s + (r.amount ?? 0), 0);
  const revenueTotal = included.reduce((s, r) => s + (r.revenue ?? 0), 0);
  const actualTotal = included.reduce((s, r) => s + (r.actual ?? 0), 0);
  if (![total, revenueTotal, actualTotal].every(Number.isSafeInteger))
    throw new Error(
      "Tổng tiền vượt giới hạn tính chính xác. Vui lòng tách file.",
    );
  return {
    included,
    excluded,
    total,
    revenueTotal,
    actualTotal,
    invalidRows: included.filter((r) => r.financialErrors?.length),
    start,
    end,
  };
}
export function compareProactiveTemplate(result, template) {
  if (!result || !template) return null;
  if (!template.records.some((row) => row.contract)) return null;
  const keys = new Set(
    result.included.filter((r) => r.contract).map((r) => normalize(r.contract)),
  );
  const oldKeys = new Set(
    template.records
      .filter((r) => r.contract)
      .map((r) => normalize(r.contract)),
  );
  return {
    onlyInTemplate: template.records.filter(
      (r) => r.contract && !keys.has(normalize(r.contract)),
    ),
    onlyInSource: result.included.filter(
      (r) => r.contract && !oldKeys.has(normalize(r.contract)),
    ),
    changed: result.included.filter((r) => {
      const old = template.records.find(
        (x) => normalize(x.contract) === normalize(r.contract),
      );
      return (
        old &&
        (old.amount !== r.amount ||
          old.actual !== r.actual ||
          old.revenue !== r.revenue)
      );
    }),
    difference: result.total - template.total,
  };
}
export const proactiveFilename = (start, end) =>
  `Bien_ban_doi_soat_Chu_dong_${start}_${end}.xlsx`;
