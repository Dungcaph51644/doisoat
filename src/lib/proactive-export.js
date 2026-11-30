import {
  NS,
  all,
  first,
  normalize,
  openWorkbook,
  rowsOf,
  headerMap,
  address,
  setCell,
  updateMerges,
} from "./ooxml.js";
import {
  resizeBody,
  styleManager,
  dateSerial,
  updateNames,
  finalizeWorkbook,
} from "./export.js";
import { parseDate, moneyOf } from "./reconcile.js";
import { moneyInWords, displayDate } from "./vietnamese.js";
import { DEFAULT_REQUEST_RECIPIENT, validateDocumentInfo } from "./document-info.js";

const labels = {
  index: "STT",
  source: "Tên CTV",
  customer: "Tên khách hàng",
  tax: "Mã số thuế",
  contract: "Số hợp đồng",
  package: "Gói dịch vụ",
  actual: "Giá trị thực hợp đồng",
  revenue: "Doanh thu tính hoa hồng",
  rate: "Hoa hồng",
  amount: "Chiết khấu",
  paidAt: "Ngày khách hàng thanh toán hợp đồng",
  account: "STK CTV",
};
const row = (doc, number) =>
  all(doc, "row").find((n) => +n.getAttribute("r") === number);
const q = (name) => `'${name.replaceAll("'", "''")}'`;
const accountText = (p) =>
  [
    ["STK", p.account],
    ["Chủ tài khoản", p.holder],
    ["Ngân hàng", p.bank],
  ]
    .filter(([, v]) => String(v || "").trim())
    .map(([label, v]) => `${label}: ${String(v).trim()}`)
    .join("\n");

async function context(bytes) {
  const wb = await openWorkbook(bytes);
  const detail = wb.sheets.find(
    (s) => normalize(s.name) === "chi tiết - chủ động",
  );
  const request = wb.sheets.find(
    (s) => normalize(s.name) === "dntt - chủ động",
  );
  if (!detail || !request)
    throw new Error(
      "Mẫu chủ động cần hai sheet “Chi tiết - Chủ động” và “DNTT - Chủ động”.",
    );
  const dd = await wb.read(detail.path),
    rd = await wb.read(request.path);
  const detailRows = rowsOf(dd, wb),
    requestRows = rowsOf(rd, wb);
  const header = detailRows.find((r) =>
    Object.values(r.cells).some(
      (c) => normalize(c.text) === "doanh thu tính hoa hồng",
    ),
  );
  if (!header) throw new Error("Mẫu chủ động thiếu hàng tiêu đề chi tiết.");
  const map = headerMap(header);
  const columns = Object.fromEntries(
    Object.entries(labels).map(([key, label]) => [
      key,
      map.get(normalize(label)),
    ]),
  );
  const missing = Object.entries(columns)
    .filter(([, col]) => !col)
    .map(([key]) => labels[key]);
  if (missing.length)
    throw new Error(`Mẫu chủ động thiếu cột: ${missing.join(", ")}.`);
  const total = detailRows.find(
    (r) =>
      r.number > header.number &&
      normalize(r.cells[columns.index]?.text) === "tổng tiền",
  );
  if (!total || total.number <= header.number + 1)
    throw new Error("Mẫu chủ động thiếu dòng chi tiết hoặc dòng TỔNG TIỀN.");
  const text = (ref) => {
    const a = address(ref);
    return (
      requestRows.find((r) => r.number === a.row)?.cells[a.col]?.text || ""
    );
  };
  for (const [ref, expected] of [
    ["A3", "GIẤY ĐỀ NGHỊ THANH TOÁN"],
    ["A9", "Số tiền:"],
    ["A10", "(Viết bằng chữ):"],
    ["A14", "STT"],
    ["C14", "Nội dung"],
    ["D14", "Số tiền"],
    ["A16", "Tổng cộng"],
  ])
    if (normalize(text(ref)) !== normalize(expected))
      throw new Error(
        "Bố cục DNTT chủ động đã thay đổi so với mẫu. Vui lòng dùng mẫu cùng cấu trúc.",
      );
  const start = header.number + 1;
  return {
    wb,
    detail,
    request,
    dd,
    rd,
    columns,
    detailRows,
    header: header.number,
    start,
    total: total.number,
  };
}
export async function inspectProactiveTemplate(bytes) {
  const c = await context(bytes);
  const records = c.detailRows
    .filter((r) => r.number >= c.start && r.number < c.total)
    .map((r) => ({
      contract: r.cells[c.columns.contract]?.text.trim() || "",
      customer: r.cells[c.columns.customer]?.text.trim() || "",
      amount: moneyOf(r.cells[c.columns.amount]?.value),
      actual: moneyOf(r.cells[c.columns.actual]?.value),
      revenue: moneyOf(r.cells[c.columns.revenue]?.value),
    }));
  const rawAccount =
    c.detailRows.find((r) => r.number === c.start)?.cells[c.columns.account]
      ?.text || "";
  const templatePayment = {
    account:
      rawAccount.match(/(?:STK|Số tài khoản)\s*:\s*([^\r\n]+)/i)?.[1].trim() ||
      "",
    holder:
      rawAccount.match(/Chủ tài khoản\s*:\s*([^\r\n]+)/i)?.[1].trim() || "",
    bank: rawAccount.match(/Ngân hàng\s*:\s*([^\r\n]+)/i)?.[1].trim() || "",
  };
  return {
    sheets: c.wb.sheets.map((s) => s.name),
    columns: c.columns,
    records,
    total: records.reduce((sum, r) => sum + (r.amount ?? 0), 0),
    templatePayment,
    rawAccount,
  };
}
export async function exportProactiveWorkbook(
  bytes,
  result,
  payment,
  requestDate,
  documentInfo,
) {
  if (!result?.included.length)
    throw new Error("Không có hợp đồng chủ động để xuất trong kỳ.");
  if (result.invalidRows.length)
    throw new Error(
      "Có dòng thiếu hoặc sai số tiền/doanh thu. Sửa file nguồn trước khi xuất.",
    );
  if (!parseDate(requestDate))
    throw new Error("Ngày lập giấy đề nghị không hợp lệ.");
  const info = documentInfo === undefined ? null : validateDocumentInfo(documentInfo);
  const {
    wb,
    detail,
    request,
    dd,
    rd,
    columns: cols,
    start,
    total,
    header,
  } = await context(bytes);
  const styles = styleManager(wb);
  const put = (doc, ref, value, kind, options = {}) =>
    setCell(doc, ref, value, {
      ...options,
      ...(kind ? { style: styles(doc, ref, kind) } : {}),
    });
  put(rd, "A5", DEFAULT_REQUEST_RECIPIENT);
  if (info) {
    put(dd, "B1", `NVKD: ${info.staffName}`, "text");
    put(rd, "A2", `Bộ phận: ${info.department}`);
    put(rd, "B6", info.staffName, "text");
    put(rd, "B7", info.department, "text");
    put(rd, "D27", info.staffName, "text", { formula: "B6", cached: info.staffName });
    put(rd, "C27", info.salesManagerName, "text");
    put(rd, "A27", info.directorName, "text");
    put(rd, "A40", info.accountantName, "text");
    put(rd, "C40", info.chiefAccountantName, "text");
    put(rd, "D40", info.paymentAccountantName, "text");
  }
  const originalMerges = all(dd, "mergeCell").map((n) => n.getAttribute("ref"));
  const resized = resizeBody(dd, start, total, result.included.length),
    end = resized.newTotal - 1;
  const account = accountText(payment || {});
  for (const [i, r] of result.included.entries()) {
    const rn = start + i;
    for (const [key, col] of Object.entries(cols)) {
      const ref = col + rn;
      if (key === "index") put(dd, ref, i + 1);
      else if (key === "source") put(dd, ref, "Chủ động", "text");
      else if (key === "account") put(dd, ref, i === 0 ? account : "", "text");
      else if (["customer", "tax", "contract", "package"].includes(key))
        put(dd, ref, r[key], "text");
      else if (key === "paidAt")
        put(dd, ref, dateSerial(r.paidAt, wb.date1904), "date");
      else if (key === "rate") put(dd, ref, r.rate, "percent");
      else if (
        key === "revenue" &&
        (r.integration ?? 0) === 0 &&
        (r.design ?? 0) === 0
      )
        put(dd, ref, r.revenue, "money", {
          formula: `${cols.actual}${rn}`,
          cached: r.revenue,
        });
      else if (key === "revenue")
        put(dd, ref, r.revenue, "money", {
          formula: `${cols.actual}${rn}-${r.integration ?? 0}-${r.design ?? 0}`,
          cached: r.revenue,
        });
      else put(dd, ref, r[key], "money"); // Chiết khấu KH is authoritative, never recomputed from rate.
    }
    row(dd, rn).setAttribute(
      "ht",
      String(
        Math.max(
          60,
          Math.ceil(r.customer.length / 16) * 13 + 8,
          result.included.length === 1 && account
            ? Math.ceil(account.length / 27) * 13 + 12
            : 0,
        ),
      ),
    );
    row(dd, rn).setAttribute("customHeight", "1");
  }
  put(dd, cols.index + resized.newTotal, "TỔNG TIỀN");
  for (const [key, value] of [
    ["actual", result.actualTotal],
    ["revenue", result.revenueTotal],
    ["amount", result.total],
  ])
    put(dd, cols[key] + resized.newTotal, value, "money", {
      formula: `SUM(${cols[key]}${start}:${cols[key]}${end})`,
      cached: value,
    });
  const shift = (ref) =>
    ref.replace(
      /(\$?[A-Z]+\$?)(\d+)/g,
      (_, col, rn) => col + (+rn >= total ? +rn + resized.delta : rn),
    );
  const merges = originalMerges
    .filter((ref) => {
      const [a, b = a] = ref.split(":").map(address);
      return b.row < start || a.row >= total;
    })
    .map(shift);
  if (end > start) merges.push(`${cols.account}${start}:${cols.account}${end}`);
  updateMerges(dd, merges);
  // Keep the original title. Staff comes from the confirmed document profile when provided.
  const oldPrint = all(wb.book, "definedName").find(
    (n) =>
      n.getAttribute("name") === "_xlnm.Print_Area" &&
      +n.getAttribute("localSheetId") === detail.index,
  )?.textContent;
  const lastCol = oldPrint?.match(/:\$([A-Z]+)\$\d+$/)?.[1] || "L";
  updateNames(
    wb,
    detail,
    total,
    resized.delta,
    `$A$1:$${lastCol}$${resized.newTotal}`,
  );
  const period = `${displayDate(result.start)}–${displayDate(result.end)}`;
  const content = `TT hoa hồng chủ động kỳ ${period}`,
    words = moneyInWords(result.total);
  put(
    rd,
    "A4",
    `Ngày ${requestDate.slice(8)} tháng ${requestDate.slice(5, 7)} năm ${requestDate.slice(0, 4)}`,
  );
  put(rd, "B8", content);
  put(rd, "B9", result.total, "money", {
    formula: `${q(detail.name)}!${cols.amount}${resized.newTotal}`,
    cached: result.total,
  });
  put(rd, "B10", words);
  put(rd, "A13", account);
  put(rd, "A15", 1);
  put(rd, "B15", dateSerial(requestDate, wb.date1904), "date");
  put(rd, "C15", content, null, { formula: "B8", cached: content });
  put(rd, "D15", result.total, "money", {
    formula: "B9",
    cached: result.total,
  });
  put(rd, "D16", result.total, "money", {
    formula: "D15",
    cached: result.total,
  });
  put(rd, "B29", result.total, "money", {
    formula: "B9",
    cached: result.total,
  });
  put(rd, "B30", words, null, { formula: "B10", cached: words });
  const requestMerges = all(rd, "mergeCell").map((n) => n.getAttribute("ref"));
  for (const ref of ["B8:D8", "B9:D9", "B10:D10", "B29:D29", "B30:D30"])
    if (!requestMerges.includes(ref)) requestMerges.push(ref);
  updateMerges(rd, requestMerges);
  for (const [rn, ht] of [
    [8, 30],
    [10, 30],
    [13, account ? 46 : 15],
    [15, 64],
    [30, 30],
  ]) {
    row(rd, rn).setAttribute("ht", ht);
    row(rd, rn).setAttribute("customHeight", "1");
  }
  updateNames(wb, request, 16, 0, "$A$1:$D$40");
  return finalizeWorkbook(wb, [
    [detail.path, dd],
    [request.path, rd],
  ]);
}
