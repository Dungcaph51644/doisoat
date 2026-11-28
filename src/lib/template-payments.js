import { normalize } from "./ooxml.js";
import { ctvInfo, ctvKey } from "./reconcile.js";

const accountText = (text) =>
  text.length <= 64 && /\d/.test(text) && /^[\p{L}\d ._-]+$/u.test(text)
    ? text
    : "";

export function parseTemplatePayment(raw) {
  const lines = String(raw || "").replace(/\r/g, "").split("\n")
    .map((line) => line.trim()).filter(Boolean);
  const payment = { account: "", holder: "", bank: "", warnings: [] };
  const labels = {
    account: /^(?:STK|Số tài khoản|Tài khoản|Account)\s*[:：]\s*(.*)$/iu,
    holder: /^(?:Tên chủ tài khoản|Chủ tài khoản|Tên tài khoản|Người thụ hưởng)\s*[:：]\s*(.*)$/iu,
    bank: /^(?:Ngân hàng|Bank)\s*[:：]\s*(.*)$/iu,
  };
  const labelled = lines.some((line) => Object.values(labels).some((re) => re.test(line)));
  if (labelled) {
    for (const line of lines) {
      const field = Object.keys(labels).find((key) => labels[key].test(line));
      if (field) {
        const value = line.match(labels[field])[1].trim();
        if (payment[field] && payment[field] !== value)
          payment.warnings.push(`Có nhiều giá trị ${field === "account" ? "số tài khoản" : field === "holder" ? "chủ tài khoản" : "ngân hàng"}; kiểm tra nội dung gốc`);
        else payment[field] = value;
      } else payment.warnings.push("Có nội dung không tách được trong ô tài khoản; kiểm tra nội dung gốc");
    }
    payment.account = accountText(payment.account);
  } else if (lines.length && accountText(lines[0])) {
    payment.account = lines[0];
    // The supported HTT layout is account / holder / bank on separate lines.
    // Two lines are ambiguous, so keep the account and let the user fill the rest.
    if (lines.length >= 3) {
      payment.holder = lines[1];
      payment.bank = lines.slice(2).join("\n");
    } else if (lines.length === 2) {
      payment.warnings.push("Chưa xác định được tên chủ tài khoản/ngân hàng từ hai dòng; bổ sung theo nội dung gốc");
    }
  }
  if (!payment.account)
    payment.warnings.push("Chưa tách được số tài khoản; nhập lại theo nội dung gốc");
  return payment;
}

export function readTemplatePayments(rows, sheet) {
  const payments = [];
  const seen = new Set();
  for (const row of rows) {
    const label = row.cells.B?.text.trim() || "";
    const raw = row.cells.E?.text.trim() || "";
    if (!label || !raw) continue;
    const parsed = parseTemplatePayment(raw);
    if (row.cells.E.numeric)
      parsed.warnings.push("Số tài khoản lưu dạng số trong mẫu; kiểm tra số 0 đầu");
    const key = ctvKey(label);
    const signature = JSON.stringify([key, parsed.account, parsed.holder, parsed.bank, raw]);
    if (seen.has(signature)) continue;
    seen.add(signature);
    payments.push({ id: `${sheet}!E${row.number}`, key, label, ...ctvInfo(label),
      ...parsed, raw, sheet, sourceRow: row.number });
  }
  return payments;
}

export function matchesTemplateCtv(group, payment) {
  if (group.key && group.key === payment.key) return true;
  const phone = (value) => String(value || "").replace(/[ ().-]/g, "");
  return normalize(group.name) === normalize(payment.name) &&
    (!group.phone || !payment.phone || phone(group.phone) === phone(payment.phone));
}
