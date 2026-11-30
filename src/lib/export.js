import {
  NS,
  all,
  first,
  xml,
  normalize,
  openWorkbook,
  rowsOf,
  headerMap,
  address,
  colName,
  setCell,
  cloneRow,
  updateMerges,
} from "./ooxml.js";
import { parseDate } from "./reconcile.js";
import { moneyInWords, displayDate } from "./vietnamese.js";
import { readTemplatePayments } from "./template-payments.js";
import { DEFAULT_REQUEST_RECIPIENT, validateDocumentInfo } from "./document-info.js";

const targetLabels = {
  index: "STT",
  ctv: "Tên CTV",
  customer: "Tên khách hàng",
  tax: "Mã số thuế khách hàng",
  contract: "Số hợp đồng",
  package: "Gói dịch vụ",
  contractValue: "Giá trị hợp đồng",
  actual: "Giá trị thực hợp đồng",
  integration: "Phí khởi tạo",
  difference: "Phí chênh",
  design: "Phí thiết kế mẫu hoá đơn",
  revenue: "Doanh thu tính hoa hồng",
  rate: "Hoa hồng",
  amount: "Chiết khấu",
  other: "Các khoản khác",
  paidAt: "Ngày khách thanh toán",
  note: "Ghi chú",
  payment: "Tổng tiền thanh toán",
};
const headerKey = (s) => normalize(s).replace(/hoá/g, "hóa");
const rangeRows = (s, from, delta) =>
  s.replace(
    /(\$?[A-Z]{1,3}\$?)(\d+)/g,
    (m, col, r) => col + (+r >= from ? +r + delta : r),
  );
const mergesOf = (doc) =>
  all(doc, "mergeCell").map((n) => n.getAttribute("ref"));
function getRow(doc, number) {
  return all(doc, "row").find((r) => +r.getAttribute("r") === number);
}
export function resizeBody(
  doc,
  start,
  oldTotal,
  count,
  { addTotal = true } = {},
) {
  const data = first(doc, "sheetData");
  const oldCount = oldTotal - start;
  const delta = count - oldCount;
  const proto = getRow(doc, start);
  const total = addTotal && getRow(doc, oldTotal)?.cloneNode(true);
  if (!proto) throw new Error("Mẫu thiếu dòng chi tiết để sao chép định dạng.");
  // Move the original footer, including row heights, cells and any formulas.
  const toMove = all(doc, "row").filter(
    (r) => +r.getAttribute("r") >= oldTotal,
  );
  for (const row of toMove) {
    const old = +row.getAttribute("r");
    row.setAttribute("r", old + delta);
    for (const c of all(row, "c")) {
      c.setAttribute("r", address(c.getAttribute("r")).col + (old + delta));
      const f = first(c, "f");
      if (f) f.textContent = rangeRows(f.textContent, oldTotal, delta);
    }
  }
  for (const row of all(doc, "row").filter(
    (r) =>
      +r.getAttribute("r") >= start &&
      +r.getAttribute("r") < start + count &&
      !toMove.includes(r),
  ))
    data.removeChild(row);
  // Remove original body rows even when shrinking leaves them below the new footer.
  for (const row of Array.from(data.childNodes).filter(
    (r) =>
      r.nodeType === 1 && !toMove.includes(r) && +r.getAttribute("r") >= start,
  ))
    data.removeChild(row);
  const next = toMove[0] || null;
  for (let i = 0; i < count; i++)
    data.insertBefore(cloneRow(doc, proto, start + i), next);
  if (total) {
    const moved = getRow(doc, start + count);
    if (moved) data.removeChild(moved);
    const cloned = cloneRow(doc, total, start + count);
    const after = Array.from(data.childNodes).find(
      (r) => r.nodeType === 1 && +r.getAttribute("r") > start + count,
    );
    data.insertBefore(cloned, after || null);
  }
  const dimension = first(doc, "dimension");
  if (dimension)
    dimension.setAttribute(
      "ref",
      rangeRows(dimension.getAttribute("ref"), oldTotal, delta),
    );
  for (const tag of ["conditionalFormatting", "dataValidation"])
    for (const n of all(doc, tag))
      if (n.getAttribute("sqref"))
        n.setAttribute(
          "sqref",
          rangeRows(n.getAttribute("sqref"), oldTotal, delta),
        );
  for (const tag of ["rowBreaks"])
    for (const n of all(doc, tag))
      for (const brk of all(n, "brk"))
        if (+brk.getAttribute("id") >= oldTotal)
          brk.setAttribute("id", +brk.getAttribute("id") + delta);
  return { delta, newTotal: start + count, oldTotal };
}

async function templateContext(bytes) {
  const wb = await openWorkbook(bytes);
  const summary = wb.sheets.find(
    (s) => normalize(s.name) === normalize("Tổng_Hợp"),
  );
  const payment = wb.sheets.find((s) => normalize(s.name) === "htt");
  const requests = wb.sheets.filter(
    (s) => !s.hidden && normalize(s.name).startsWith("dntt"),
  );
  if (!summary || !payment || requests.length !== 1)
    throw new Error(
      "Mẫu cần sheet “Tổng_Hợp”, “HTT” và một sheet “dntt” đang hiện (như “dntt moi ”). Các mẫu có bố cục khác cần được ánh xạ riêng.",
    );
  const request = requests[0];
  const [sd, pd, rd] = await Promise.all([
    wb.read(summary.path),
    wb.read(payment.path),
    wb.read(request.path),
  ]);
  const sr = rowsOf(sd, wb),
    pr = rowsOf(pd, wb),
    rr = rowsOf(rd, wb);
  const header = sr.find((r) =>
    Object.values(r.cells).some((c) => normalize(c.text) === "tên ctv"),
  );
  if (!header)
    throw new Error("Không tìm thấy hàng tiêu đề “Tên CTV” trong mẫu.");
  headerMap(header); // Reject ambiguous duplicate headers.
  const hm = new Map(
    Object.entries(header.cells).map(([col, c]) => [headerKey(c.text), col]),
  );
  const columns = Object.fromEntries(
    Object.entries(targetLabels).map(([key, label]) => [
      key,
      hm.get(headerKey(label)),
    ]),
  );
  const missing = Object.entries(columns)
    .filter(([, col]) => !col)
    .map(([k]) => targetLabels[k]);
  if (missing.length)
    throw new Error(`Mẫu Tổng_Hợp thiếu cột: ${missing.join(", ")}.`);
  const total = sr.find(
    (r) =>
      r.number > header.number &&
      /^tổng(?: cộng)?$/i.test(r.cells[columns.index]?.text.trim()),
  );
  if (!total || total.number <= header.number + 1)
    throw new Error("Mẫu thiếu dòng tổng hoặc dòng chi tiết.");
  const lookup = (rows, ref) => {
    const a = address(ref);
    return rows.find((r) => r.number === a.row)?.cells[a.col]?.text || "";
  };
  const expected = [
    [pr, "A1", "STT"],
    [pr, "B1", "TÊN ĐẠI LÝ/ CTV"],
    [pr, "C1", "SỐ TIỀN"],
    [pr, "E2", "CHUYỂN KHOẢN/ SỐ TÀI KHOẢN"],
    [rr, "A4", "GIẤY ĐỀ NGHỊ THANH TOÁN"],
    [rr, "A11", "Số tiền:"],
    [rr, "A12", "(Viết bằng chữ):"],
    [rr, "A16", "STT"],
    [rr, "C16", "Nội dung"],
    [rr, "D16", "Số tiền"],
    [rr, "A18", "Tổng cộng"],
  ];
  if (
    expected.some(
      ([rows, ref, label]) => normalize(lookup(rows, ref)) !== normalize(label),
    )
  )
    throw new Error(
      "Bố cục HTT hoặc giấy đề nghị đã thay đổi so với mẫu được hỗ trợ. Vui lòng dùng mẫu gốc hoặc mẫu cùng cấu trúc.",
    );
  const hasText = (row) => Object.values(row.cells).some((cell) => cell.text.trim());
  const paymentTotal = pr.find((row) => row.number >= 3 &&
    [row.cells.A?.text, row.cells.B?.text].some((text) => /^tổng(?: cộng)?$/iu.test(normalize(text))));
  const paymentRows = pr.filter((row) => row.number >= 3 &&
    (!paymentTotal || row.number < paymentTotal.number) && hasText(row));
  if (!getRow(pd, 3) || paymentRows.some((row) => !row.cells.B?.text.trim()) ||
    (paymentTotal && pr.some((row) => row.number > paymentTotal.number && hasText(row))))
    throw new Error(
      "Bảng HTT cần dữ liệu CTV từ dòng 3, tên CTV ở cột B, tài khoản ở cột E và dòng tổng (nếu có) ở cuối bảng.",
    );
  return {
    wb,
    summary,
    payment,
    request,
    sd,
    pd,
    rd,
    columns,
    header: header.number,
    total: total.number,
    paymentTotal: paymentTotal?.number || Math.max(4, ...paymentRows.map((row) => row.number + 1)),
    paymentRows,
  };
}
export async function inspectTemplate(bytes) {
  const c = await templateContext(bytes);
  return {
    sheets: c.wb.sheets.map((s) => ({ name: s.name, hidden: s.hidden })),
    updated: [c.summary.name, c.payment.name, c.request.name],
    columns: c.columns,
    header: c.header,
    totalRow: c.total,
    templatePayments: readTemplatePayments(c.paymentRows, c.payment.name),
  };
}

export function styleManager(wb) {
  const xfs = first(wb.styles, "cellXfs");
  const cache = new Map();
  let fmts = first(wb.styles, "numFmts");
  if (!fmts) {
    fmts = wb.styles.createElementNS(NS, "numFmts");
    wb.styles.documentElement.insertBefore(
      fmts,
      wb.styles.documentElement.firstChild,
    );
  }
  let dateId = all(fmts, "numFmt")
    .find((n) => n.getAttribute("formatCode") === "dd/mm/yyyy")
    ?.getAttribute("numFmtId");
  if (!dateId) {
    dateId =
      Math.max(
        163,
        ...all(fmts, "numFmt").map((n) => +n.getAttribute("numFmtId")),
      ) + 1;
    const n = wb.styles.createElementNS(NS, "numFmt");
    n.setAttribute("numFmtId", dateId);
    n.setAttribute("formatCode", "dd/mm/yyyy");
    fmts.appendChild(n);
    fmts.setAttribute("count", all(fmts, "numFmt").length);
  }
  return (doc, ref, kind) => {
    const c = all(getRow(doc, address(ref).row), "c").find(
      (c) => c.getAttribute("r") === ref,
    );
    const base = +(c?.getAttribute("s") || 0);
    const fmt = { text: 49, money: 3, percent: 9, date: dateId }[kind];
    const key = `${base}:${fmt}`;
    if (!cache.has(key)) {
      const original = Array.from(xfs.childNodes).filter(
        (n) => n.nodeType === 1,
      )[base];
      const n = original.cloneNode(true);
      n.setAttribute("numFmtId", fmt);
      n.setAttribute("applyNumberFormat", "1");
      const index = all(xfs, "xf").length;
      xfs.appendChild(n);
      xfs.setAttribute("count", index + 1);
      cache.set(key, index);
    }
    return cache.get(key);
  };
}
export function dateSerial(date, date1904) {
  return Math.round(
    (Date.parse(date + "T00:00:00Z") -
      Date.UTC(date1904 ? 1904 : 1899, date1904 ? 0 : 11, date1904 ? 1 : 30)) /
      86400000,
  );
}
const quoteSheet = (name) => `'${name.replaceAll("'", "''")}'`;
export function updateNames(wb, sheet, oldTotal, delta, printArea, filter) {
  let names = first(wb.book, "definedNames");
  if (!names) {
    names = wb.book.createElementNS(NS, "definedNames");
    wb.book.documentElement.insertBefore(
      names,
      first(wb.book, "calcPr") || null,
    );
  }
  const own = all(names, "definedName").filter(
    (n) =>
      +n.getAttribute("localSheetId") === sheet.index &&
      n.hasAttribute("localSheetId"),
  );
  for (const n of own)
    if (delta) n.textContent = rangeRows(n.textContent, oldTotal, delta);
  function set(name, value) {
    let n = own.find((n) => n.getAttribute("name") === name);
    if (!n) {
      n = wb.book.createElementNS(NS, "definedName");
      n.setAttribute("name", name);
      n.setAttribute("localSheetId", sheet.index);
      names.appendChild(n);
    }
    n.textContent = `${quoteSheet(sheet.name)}!${value}`;
  }
  set("_xlnm.Print_Area", printArea);
  if (filter) set("_xlnm._FilterDatabase", filter);
}

export async function exportWorkbook(template, result, payments, requestDate, documentInfo) {
  if (!result.included.length)
    throw new Error("Không có hợp đồng để xuất trong kỳ này.");
  if (result.invalidAmounts.length)
    throw new Error(
      "Có chiết khấu không hợp lệ. Vui lòng sửa file nguồn trước khi xuất.",
    );
  if (!parseDate(requestDate))
    throw new Error("Ngày lập giấy đề nghị thanh toán không hợp lệ.");
  const info = documentInfo === undefined ? null : validateDocumentInfo(documentInfo);
  const c = await templateContext(template);
  const { wb, sd, pd, rd, columns: cols } = c;
  const style = styleManager(wb);
  const put = (doc, ref, value, kind, options = {}) =>
    setCell(doc, ref, value, {
      ...options,
      ...(kind ? { style: style(doc, ref, kind) } : {}),
    });
  put(rd, "A7", DEFAULT_REQUEST_RECIPIENT);
  if (info) {
    put(sd, "C2", info.staffName, "text");
    put(rd, "A2", `Bộ phận: ${info.department}`);
    put(rd, "B8", info.staffName, "text");
    put(rd, "B9", info.department, "text");
    put(rd, "D28", info.staffName, "text", { formula: "B8", cached: info.staffName });
    put(rd, "C28", info.salesManagerName, "text");
    put(rd, "A28", info.directorName, "text");
    // The accountant signs across the same two columns as the role caption.
    // Some templates leave these cells unmerged and unformatted while blank.
    updateMerges(rd, [...mergesOf(rd).filter((ref) => !["A40", "B40", "A40:B40"].includes(ref)), "A40:B40"]);
    put(rd, "B40", "");
    setCell(rd, "A40", info.accountantName, { style: style(rd, "C40", "text") });
    put(rd, "C40", info.chiefAccountantName, "text");
    put(rd, "D40", info.paymentAccountantName, "text");
  }
  const start = c.header + 1;
  const end = start + result.included.length - 1;
  const revenues = result.included.map((r) =>
    r.actual == null ? null : r.actual - (r.integration ?? 0) - (r.design ?? 0),
  );
  const oldMerges = mergesOf(sd);
  const summaryResize = resizeBody(sd, start, c.total, result.included.length);
  let running = start;
  const groupRanges = [];
  for (const g of result.groups) {
    groupRanges.push({ start: running, end: running + g.records.length - 1 });
    running += g.records.length;
  }
  result.included.forEach((r, i) => {
    const rn = start + i;
    for (const [key, col] of Object.entries(cols)) {
      const ref = col + rn;
      if (key === "index") put(sd, ref, i + 1);
      else if (key === "ctv")
        put(
          sd,
          ref,
          groupRanges.some((g) => g.start === rn) ? r.ctv : "",
          "text",
        );
      else if (["customer", "tax", "contract", "package"].includes(key))
        put(sd, ref, r[key], "text");
      else if (
        ["contractValue", "actual", "integration", "design", "amount"].includes(
          key,
        )
      )
        put(sd, ref, r[key], "money");
      else if (key === "rate") put(sd, ref, r.rate === null ? r.rawRate || "" : r.rate, r.rate === null ? "text" : "percent");
      else if (key === "revenue") {
        if (revenues[i] === null) put(sd, ref, "");
        else
          put(sd, ref, revenues[i], "money", {
            formula: `${cols.actual}${rn}-SUM(${cols.integration}${rn},${cols.difference}${rn},${cols.design}${rn})`,
            cached: revenues[i],
          });
      } else if (key === "paidAt")
        put(sd, ref, r.paidAt ? dateSerial(r.paidAt, wb.date1904) : r.rawDate || "", r.paidAt ? "date" : "text");
      else if (key === "payment")
        put(sd, ref, r.amount, "money", {
          formula: `${cols.amount}${rn}`,
          cached: r.amount,
        });
      else put(sd, ref, ""); // No source for difference fees/other charges/notes.
    }
  });
  const totalRow = summaryResize.newTotal;
  put(sd, cols.index + totalRow, "TỔNG");
  for (const key of [
    "contractValue",
    "actual",
    "integration",
    "design",
    "revenue",
    "amount",
    "payment",
  ]) {
    const sum =
      key === "payment"
        ? result.total
        : key === "revenue"
          ? revenues.reduce((s, value) => s + (value ?? 0), 0)
          : result.included.reduce((s, r) => s + (r[key] ?? 0), 0);
    put(sd, cols[key] + totalRow, sum, "money", {
      formula: `SUM(${cols[key]}${start}:${cols[key]}${end})`,
      cached: sum,
    });
  }
  const keptMerges = oldMerges
    .filter((ref) => {
      const [a, b = a] = ref.split(":").map(address);
      return b.row < start || a.row >= c.total;
    })
    .map((ref) => rangeRows(ref, c.total, summaryResize.delta));
  updateMerges(sd, [
    ...keptMerges,
    ...groupRanges
      .filter((g) => g.end > g.start)
      .map((g) => `${cols.ctv}${g.start}:${cols.ctv}${g.end}`),
  ]);
  put(
    sd,
    "A1",
    `DANH SÁCH ĐỐI SOÁT KHÁCH HÀNG NGUỒN CTV KỲ ${displayDate(result.start)}–${displayDate(result.end)}`,
  );
  const filter = first(sd, "autoFilter");
  if (filter) filter.setAttribute("ref", `A${c.header}:R${end}`);
  updateNames(
    wb,
    c.summary,
    c.total,
    summaryResize.delta,
    `$A$1:$R$${totalRow}`,
    `$A$${c.header}:$R$${end}`,
  );

  // HTT: retain the two original header rows and use the original styled detail row.
  const paymentMerges = mergesOf(pd);
  const pr = resizeBody(pd, 3, c.paymentTotal, result.groups.length, { addTotal: false });
  result.groups.forEach((g, i) => {
    const rn = i + 3,
      gr = groupRanges[i],
      p = payments[g.key] || {};
    put(pd, `A${rn}`, i + 1);
    put(pd, `B${rn}`, g.label, "text");
    put(pd, `C${rn}`, g.total, "money", {
      formula: `SUM(${quoteSheet(c.summary.name)}!${cols.payment}${gr.start}:${cols.payment}${gr.end})`,
      cached: g.total,
    });
    put(
      pd,
      `E${rn}`,
      [p.account, p.holder, p.bank]
        .map((v) => String(v || "").trim())
        .filter(Boolean)
        .join("\n"),
      "text",
    );
    put(pd, `F${rn}`, "x");
    put(pd, `G${rn}`, "x");
    getRow(pd, rn).setAttribute("ht", "62");
    getRow(pd, rn).setAttribute("customHeight", "1");
  });
  const paymentTotal = cloneRow(pd, getRow(pd, 3), pr.newTotal);
  const paymentData = first(pd, "sheetData");
  const oldPaymentTotal = getRow(pd, pr.newTotal);
  if (oldPaymentTotal) paymentData.replaceChild(paymentTotal, oldPaymentTotal);
  else paymentData.appendChild(paymentTotal);
  paymentTotal.setAttribute("ht", "28");
  paymentTotal.setAttribute("customHeight", "1");
  const totalStyle = (col) =>
    all(getRow(sd, totalRow), "c")
      .find((n) => n.getAttribute("r") === col + totalRow)
      .getAttribute("s");
  setCell(pd, `B${pr.newTotal}`, "TỔNG CỘNG", {
    style: totalStyle(cols.index),
  });
  setCell(pd, `C${pr.newTotal}`, result.total, {
    style: totalStyle(cols.amount),
    formula: `SUM(C3:C${pr.newTotal - 1})`,
    cached: result.total,
  });
  updateMerges(pd, paymentMerges.filter((ref) => ref.split(":").every((part) => address(part).row < 3)));
  updateNames(wb, c.payment, c.paymentTotal, pr.delta, `$A$1:$K$${pr.newTotal}`);

  // Payment request: one item for the entire period; CTV details remain in HTT.
  const reqMerges = mergesOf(rd);
  const rr = resizeBody(rd, 17, 18, 1);
  const period = `${displayDate(result.start)}–${displayDate(result.end)}`;
  put(
    rd,
    "A5",
    `Ngày ${requestDate.slice(8)} tháng ${requestDate.slice(5, 7)} năm ${requestDate.slice(0, 4)}`,
  );
  put(rd, "B10", `TT hoa hồng CTV kỳ ${period}`);
  put(rd, "B11", result.total, "money", {
    formula: `D${rr.newTotal}`,
    cached: result.total,
  });
  put(rd, "B12", moneyInWords(result.total));
  // B10/B12 are free text in the original template. Merge the otherwise blank cells
  // to prevent long periods and amount words from being clipped in print.
  const requestMerges = reqMerges.map((ref) => rangeRows(ref, 18, rr.delta));
  for (const range of ["B10:E10", "B11:E11", "B12:E12"])
    if (!requestMerges.includes(range)) requestMerges.push(range);
  updateMerges(rd, requestMerges);
  getRow(rd, 10).setAttribute("ht", "34");
  getRow(rd, 10).setAttribute("customHeight", "1");
  getRow(rd, 12).setAttribute("ht", "34");
  getRow(rd, 12).setAttribute("customHeight", "1");
  put(rd, "A17", 1);
  put(rd, "B17", dateSerial(requestDate, wb.date1904), "date");
  put(rd, "C17", `TT hoa hồng CTV kỳ ${period}`);
  put(rd, "D17", result.total, "money", {
    formula: `${quoteSheet(c.payment.name)}!C${pr.newTotal}`,
    cached: result.total,
  });
  getRow(rd, 17).setAttribute("ht", "64");
  getRow(rd, 17).setAttribute("customHeight", "1");
  put(rd, `A${rr.newTotal}`, "Tổng cộng");
  put(rd, `D${rr.newTotal}`, result.total, "money", {
    formula: `SUM(D17:D${rr.newTotal - 1})`,
    cached: result.total,
  });
  updateNames(wb, c.request, 18, rr.delta, `$A$1:$E$${41 + rr.delta}`);

  return finalizeWorkbook(wb, [
    [c.summary.path, sd],
    [c.payment.path, pd],
    [c.request.path, rd],
  ]);
}

export async function finalizeWorkbook(wb, worksheets) {
  // Cached results make the workbook readable immediately. Excel can recalculate links.
  const calc = first(wb.book, "calcPr");
  if (calc) {
    calc.setAttribute("fullCalcOnLoad", "1");
    calc.setAttribute("forceFullCalc", "1");
  }
  wb.zip.remove("xl/calcChain.xml");
  for (const n of Array.from(wb.rels.documentElement.childNodes))
    if (n.nodeType === 1 && /\/calcChain$/.test(n.getAttribute("Type")))
      wb.rels.documentElement.removeChild(n);
  const contentTypes = await wb.read("[Content_Types].xml");
  for (const n of Array.from(contentTypes.documentElement.childNodes))
    if (n.nodeType === 1 && n.getAttribute("PartName") === "/xl/calcChain.xml")
      contentTypes.documentElement.removeChild(n);
  for (const [path, doc] of [
    ...worksheets,
    ["xl/styles.xml", wb.styles],
    ["xl/workbook.xml", wb.book],
    ["xl/_rels/workbook.xml.rels", wb.rels],
    ["[Content_Types].xml", contentTypes],
  ])
    wb.zip.file(path, xml(doc));
  return wb.zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}
export const exportFilename = (start, end) =>
  `Bien_ban_doi_soat_CTV_${start}_${end}.xlsx`;
