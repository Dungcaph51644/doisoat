import { openWorkbook, rowsOf, normalize, headerMap } from "./ooxml.js";

export const SOURCE_COLUMNS = {
  ctv: "Tên đại lý",
  customer: "Tên khách hàng",
  tax: "Mã số thuế",
  contract: "Số hợp đồng",
  package: "Gói dịch vụ",
  actual: "Giá trị thực hợp đồng",
  contractValue: "Giá trị hợp đồng",
  integration: "Phí tích hợp",
  design: "Phí tạo mẫu hóa đơn",
  rate: "Hoa hồng",
  amount: "Chiết khấu đại lý",
  paidAt: "Ngày khách hàng TT HĐ",
};
const required = [
  "ctv",
  "customer",
  "tax",
  "contract",
  "rate",
  "amount",
  "paidAt",
];
const iso = (y, m, d) => {
  const v = new Date(Date.UTC(y, m - 1, d));
  return v.getUTCFullYear() === y &&
    v.getUTCMonth() === m - 1 &&
    v.getUTCDate() === d
    ? `${String(y).padStart(4, "0")}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`
    : null;
};
export function parseDate(value, date1904 = false) {
  if (typeof value === "number") {
    if (!Number.isFinite(value) || value < 1 || value > 2958465) return null;
    const day = Math.floor(value);
    if (!date1904 && day === 60) return null;
    const stamp = date1904
      ? Date.UTC(1904, 0, 1) + day * 86400000
      : Date.UTC(1899, 11, 31) + (day > 60 ? day - 1 : day) * 86400000;
    return new Date(stamp).toISOString().slice(0, 10);
  }
  const s = String(value ?? "").trim();
  let m = s.match(
    /^(\d{4})[/-](\d{1,2})[/-](\d{1,2})(?:[ T]\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?)?$/,
  );
  if (m) return iso(+m[1], +m[2], +m[3]);
  m = s.match(
    /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})(?:[ T]\d{1,2}:\d{2}(?::\d{2})?)?$/,
  );
  return m ? iso(+m[3], +m[2], +m[1]) : null;
}
export function rateOf(value) {
  if (typeof value === "number")
    return Number.isFinite(value) && value >= 0 && value <= 100
      ? value > 1
        ? value / 100
        : value
      : null;
  const s = String(value ?? "")
    .trim()
    .replace(/\s/g, "")
    .replace(",", ".");
  if (!s || s === "%") return 0;
  if (!/^\d+(\.\d+)?%?$/.test(s)) return null;
  const n = Number(s.replace("%", ""));
  return n <= 100 ? (s.endsWith("%") || n > 1 ? n / 100 : n) : null;
}
export function moneyOf(value) {
  if (typeof value === "number")
    return Number.isSafeInteger(value) ? value : null;
  const s = String(value ?? "")
    .trim()
    .replace(/\s*(?:VNĐ|VND|đ|đồng)\s*$/i, "")
    .replace(/\s/g, "");
  if (!s) return null;
  if (/^-?\d+$/.test(s)) {
    const n = Number(s);
    return Number.isSafeInteger(n) ? n : null;
  }
  if (
    /^-?\d{1,3}([.,]\d{3})+$/.test(s) &&
    !(s.includes(".") && s.includes(","))
  ) {
    const n = Number(s.replace(/[.,]/g, ""));
    return Number.isSafeInteger(n) ? n : null;
  }
  return null;
}
export const ctvKey = (text) =>
  normalize(text).replace(
    /\s+(\d[\d .()+-]{7,})$/,
    (_, phone) => "|" + phone.replace(/[^\d+]/g, ""),
  );
export function ctvInfo(text) {
  const parts = String(text)
    .trim()
    .split(/\n/)
    .map((s) => s.trim())
    .filter(Boolean);
  const phone = parts.find((s) => /^[+\d][\d ().-]{7,}$/.test(s)) || "";
  return {
    name: parts.filter((s) => s !== phone).join(" ") || "Chưa có tên CTV",
    phone,
  };
}

export async function readSource(bytes) {
  const wb = await openWorkbook(bytes);
  const candidates = [];
  for (const sheet of wb.sheets.filter((s) => !s.hidden)) {
    const doc = await wb.read(sheet.path);
    const rows = rowsOf(doc, wb);
    const headers = rows.filter(
      (r) =>
        r.number <= 50 &&
        Object.values(r.cells).some(
          (c) => normalize(c.text) === normalize(SOURCE_COLUMNS.paidAt),
        ),
    );
    for (const row of headers) {
      const map = headerMap(row);
      const missing = required.filter(
        (k) => !map.has(normalize(SOURCE_COLUMNS[k])),
      );
      if (missing.length)
        throw new Error(
          `Sheet “${sheet.name}” thiếu cột: ${missing.map((k) => SOURCE_COLUMNS[k]).join(", ")}.`,
        );
      candidates.push({ sheet, rows, row, map });
    }
  }
  if (candidates.length !== 1)
    throw new Error(
      candidates.length
        ? "Có nhiều bảng nguồn phù hợp. Vui lòng chỉ giữ một bảng dữ liệu trong file tải lên."
        : "Không tìm thấy bảng nguồn có cột “Ngày khách hàng TT HĐ”. Vui lòng giữ nguyên tên cột xuất từ hệ thống.",
    );
  const { sheet, rows, row: header, map } = candidates[0];
  const mapping = Object.fromEntries(
    Object.entries(SOURCE_COLUMNS).map(([k, label]) => [
      k,
      { label, col: map.get(normalize(label)) || "" },
    ]),
  );
  const records = [];
  for (const row of rows.filter((r) => r.number > header.number)) {
    const get = (k) => row.cells[mapping[k].col] || { text: "", value: "" };
    if (
      Object.values(row.cells).some((c) =>
        /^tổng (?:tiền|cộng|toàn)/i.test(c.text.trim()),
      ) &&
      !get("contract").text.trim()
    )
      continue;
    if (
      !["ctv", "customer", "tax", "contract", "paidAt", "rate"].some((k) =>
        get(k).text.trim(),
      )
    )
      continue;
    const r = { sourceRow: row.number, sourceSheet: sheet.name, warnings: [] };
    for (const k of Object.keys(SOURCE_COLUMNS)) r[k] = get(k).text.trim();
    r.ctv = get("ctv").text.trim().replace(/\r\n/g, "\n");
    r.key = r.ctv ? ctvKey(r.ctv) : `missing:${sheet.name}:${row.number}`;
    r.paidAt = parseDate(get("paidAt").value, wb.date1904);
    r.rawDate = get("paidAt").text;
    r.rate = rateOf(get("rate").value);
    r.rawRate = get("rate").text;
    for (const k of [
      "amount",
      "actual",
      "contractValue",
      "integration",
      "design",
    ])
      r[k] = moneyOf(get(k).value);
    for (const k of ["ctv", "customer", "tax", "contract"])
      if (!r[k]) r.warnings.push(`Thiếu ${SOURCE_COLUMNS[k].toLowerCase()}`);
    for (const k of ["tax", "contract"])
      if (get(k).numeric)
        r.warnings.push(
          `${SOURCE_COLUMNS[k]} được lưu dạng số trong nguồn; cần kiểm tra số 0 đầu`,
        );
    const { phone } = ctvInfo(r.ctv);
    if (!phone) r.warnings.push("Thiếu số điện thoại CTV");
    else if (!/^(0\d{9}|\+84\d{9})$/.test(phone.replace(/[ ().-]/g, "")))
      r.warnings.push(`Số điện thoại CTV cần kiểm tra: ${phone}`);
    if (r.amount === null)
      r.warnings.push(
        "Chiết khấu đại lý bị trống hoặc không phải số tiền VND nguyên hợp lệ",
      );
    else if (r.amount < 0) r.warnings.push("Chiết khấu âm; cần kiểm tra");
    if (!r.paidAt)
      r.warnings.push("Ngày khách hàng TT HĐ bị trống hoặc không hợp lệ");
    records.push(r);
  }
  const contractGroups = new Map();
  const compositeGroups = new Map();
  for (const r of records) {
    if (r.contract) {
      const k = normalize(r.contract);
      contractGroups.set(k, [...(contractGroups.get(k) || []), r]);
    }
    if (r.tax && r.paidAt) {
      const k = [normalize(r.tax), r.paidAt, r.amount, r.rate].join("|");
      compositeGroups.set(k, [...(compositeGroups.get(k) || []), r]);
    }
  }
  for (const [groups, label] of [
    [contractGroups, "Nghi trùng số hợp đồng"],
    [compositeGroups, "Cùng MST, ngày thanh toán, hoa hồng và số tiền"],
  ])
    for (const group of groups.values())
      if (group.length > 1)
        for (const r of group)
          r.warnings.push(
            `${label} với dòng ${group
              .filter((x) => x !== r)
              .map((x) => x.sourceRow)
              .join(", ")}; vẫn giữ dòng`,
          );
  return {
    records,
    mapping,
    sheet: sheet.name,
    headerRow: header.number,
    missingOptional: Object.entries(mapping)
      .filter(([, v]) => !v.col)
      .map(([, v]) => v.label),
  };
}

export function reconcile(source, start, end) {
  if (!parseDate(start) || !parseDate(end))
    throw new Error(
      "Vui lòng nhập đầy đủ ngày bắt đầu và ngày kết thúc hợp lệ.",
    );
  if (start > end)
    throw new Error("Ngày bắt đầu phải trước hoặc trùng ngày kết thúc.");
  const included = [],
    excluded = [];
  for (const r of source.records) {
    const reasons = [];
    if (!r.paidAt)
      reasons.push("Ngày khách hàng TT HĐ không hợp lệ hoặc bị trống");
    else if (r.paidAt < start || r.paidAt > end)
      reasons.push("Ngoài kỳ đối soát");
    if (r.rate === null) reasons.push("Hoa hồng không hợp lệ");
    else if (r.rate === 0) reasons.push("Hoa hồng 0%, trống hoặc chỉ ghi “%”");
    else if (Math.abs(r.rate - 0.4) < 1e-10)
      reasons.push("Hoa hồng 40% — nguồn thuế");
    if (reasons.length) excluded.push({ ...r, reasons });
    else included.push(r);
  }
  return summarizeCtv(included, start, end, excluded);
}

// Summarize an explicit user selection without reapplying automatic exclusions.
export function summarizeCtv(included, start, end, excluded = []) {
  const groupsMap = new Map();
  for (const r of included) {
    if (!groupsMap.has(r.key))
      groupsMap.set(r.key, {
        key: r.key,
        label: r.ctv,
        ...ctvInfo(r.ctv),
        records: [],
        total: 0,
      });
    const g = groupsMap.get(r.key);
    g.records.push(r);
    g.total += r.amount ?? 0;
    if (!Number.isSafeInteger(g.total))
      throw new Error(
        "Tổng tiền CTV vượt giới hạn tính chính xác. Vui lòng tách file.",
      );
  }
  const groups = [...groupsMap.values()];
  const total = groups.reduce((s, g) => s + g.total, 0);
  if (!Number.isSafeInteger(total))
    throw new Error(
      "Tổng tiền vượt giới hạn tính chính xác. Vui lòng tách file.",
    );
  return {
    included: groups.flatMap((g) => g.records),
    excluded,
    groups,
    total,
    invalidAmounts: included.filter((r) => r.amount === null),
    start,
    end,
  };
}
export function paymentWarnings(groups, payments) {
  return groups.flatMap((g) => {
    const p = payments[g.key] || {};
    const missing = [
      ["holder", "tên chủ tài khoản"],
      ["account", "số tài khoản"],
      ["bank", "ngân hàng"],
    ]
      .filter(([k]) => !String(p[k] || "").trim())
      .map(([, label]) => label);
    return missing.length
      ? [{ key: g.key, name: g.name, message: `Chưa có ${missing.join(", ")}` }]
      : [];
  });
}
