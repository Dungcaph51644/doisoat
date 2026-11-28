const digits = [
  "không",
  "một",
  "hai",
  "ba",
  "bốn",
  "năm",
  "sáu",
  "bảy",
  "tám",
  "chín",
];
function triplet(n, full) {
  const h = Math.floor(n / 100),
    t = Math.floor(n / 10) % 10,
    u = n % 10;
  const out = [];
  if (h || full) out.push(digits[h], "trăm");
  if (t > 1) out.push(digits[t], "mươi");
  else if (t === 1) out.push("mười");
  else if (u && (h || full)) out.push("lẻ");
  if (u)
    out.push(u === 1 && t > 1 ? "mốt" : u === 5 && t > 0 ? "lăm" : digits[u]);
  return out.join(" ");
}
export function moneyInWords(amount) {
  if (!Number.isSafeInteger(amount))
    throw new Error("Số tiền bằng chữ cần số nguyên trong giới hạn an toàn.");
  if (!amount) return "Không đồng";
  const negative = amount < 0;
  let n = Math.abs(amount),
    i = 0;
  const groups = [];
  const units = ["", "nghìn", "triệu", "tỷ", "nghìn tỷ", "triệu tỷ"];
  while (n) {
    groups.push(n % 1000);
    n = Math.floor(n / 1000);
  }
  const out = [];
  for (i = groups.length - 1; i >= 0; i--)
    if (groups[i])
      out.push(
        triplet(groups[i], i !== groups.length - 1 && groups[i] < 100),
        units[i],
      );
  const s = (negative ? "âm " : "") + out.filter(Boolean).join(" ") + " đồng";
  return s[0].toUpperCase() + s.slice(1);
}
export const formatMoney = (n) => new Intl.NumberFormat("vi-VN").format(n);
export const displayDate = (s) => (s ? s.split("-").reverse().join("/") : "—");
