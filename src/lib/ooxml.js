import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";

export const NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
export const all = (n, tag) => Array.from(n.getElementsByTagNameNS(NS, tag));
export const first = (n, tag) => all(n, tag)[0];
export const xml = (n) => new XMLSerializer().serializeToString(n);
export function parse(s) {
  let error = "";
  const doc = new DOMParser({
    errorHandler: {
      warning: () => {},
      error: (s) => {
        error = s;
      },
      fatalError: (s) => {
        error = s;
      },
    },
  }).parseFromString(s, "application/xml");
  if (error || !doc?.documentElement)
    throw new Error("Cấu trúc XML trong file Excel không hợp lệ.");
  return doc;
}
export function colNumber(s) {
  return [...s].reduce((v, c) => v * 26 + c.charCodeAt(0) - 64, 0);
}
export function colName(n) {
  let s = "";
  for (; n > 0; n = Math.floor((n - 1) / 26))
    s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}
export function address(ref) {
  const m = ref.match(/^\$?([A-Z]+)\$?(\d+)$/);
  if (!m) throw new Error(`Địa chỉ ô không hỗ trợ: ${ref}`);
  return { col: m[1], row: +m[2] };
}
export const normalize = (s) =>
  String(s ?? "")
    .normalize("NFC")
    .trim()
    .replace(/\s+/g, " ")
    .toLocaleLowerCase("vi");

export async function openWorkbook(bytes) {
  if (bytes.byteLength > 25 * 1024 * 1024)
    throw new Error("File vượt quá 25 MB. Vui lòng tách dữ liệu theo kỳ.");
  let zip;
  try {
    zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
  } catch {
    throw new Error(
      "Không đọc được file .xlsx. File có thể bị hỏng, có mật khẩu hoặc không đúng định dạng.",
    );
  }
  const entries = Object.values(zip.files);
  if (
    entries.length > 3000 ||
    entries.reduce((s, f) => s + (f._data?.uncompressedSize || 0), 0) >
      100 * 1024 * 1024
  )
    throw new Error("File có quá nhiều dữ liệu giải nén (giới hạn 100 MB).");
  const read = async (p) => {
    const f = zip.file(p);
    if (!f) throw new Error(`File Excel thiếu thành phần ${p}.`);
    return parse(await f.async("string"));
  };
  const book = await read("xl/workbook.xml");
  const rels = await read("xl/_rels/workbook.xml.rels");
  const relationships = Array.from(rels.documentElement.childNodes).filter(
    (n) => n.nodeType === 1,
  );
  const shared = zip.file("xl/sharedStrings.xml");
  const strings = shared
    ? all(parse(await shared.async("string")), "si").map((n) =>
        all(n, "t")
          .map((t) => t.textContent)
          .join(""),
      )
    : [];
  const styles = await read("xl/styles.xml");
  const formats = Object.fromEntries(
    all(styles, "numFmt").map((n) => [
      n.getAttribute("numFmtId"),
      n.getAttribute("formatCode"),
    ]),
  );
  const xfs = Array.from(first(styles, "cellXfs")?.childNodes || []).filter(
    (n) => n.nodeType === 1,
  );
  const sheets = all(book, "sheet").map((s, index) => {
    const id = s.getAttribute("r:id");
    const rel = relationships.find((r) => r.getAttribute("Id") === id);
    const target = rel?.getAttribute("Target");
    if (!target || rel.getAttribute("TargetMode") === "External")
      throw new Error("Liên kết worksheet không hợp lệ.");
    const path = target.startsWith("/")
      ? target.slice(1)
      : `xl/${target.replace(/^\.\//, "")}`;
    if (path.includes(".."))
      throw new Error("Đường dẫn worksheet không được hỗ trợ.");
    return {
      name: s.getAttribute("name"),
      index,
      path,
      hidden:
        s.getAttribute("state") === "hidden" ||
        s.getAttribute("state") === "veryHidden",
    };
  });
  const date1904 = ["1", "true"].includes(
    first(book, "workbookPr")?.getAttribute("date1904"),
  );
  function cell(c) {
    if (!c) return { value: "", text: "", type: "", formula: "" };
    const type = c.getAttribute("t");
    const raw = first(c, "v")?.textContent;
    const formula = first(c, "f")?.textContent || "";
    let value =
      type === "s"
        ? (strings[Number(raw)] ?? "")
        : type === "inlineStr"
          ? all(c, "t")
              .map((t) => t.textContent)
              .join("")
          : type === "str" || type === "e"
            ? (raw ?? "")
            : raw === undefined || raw === ""
              ? ""
              : Number(raw);
    if (typeof value === "number" && !Number.isFinite(value)) value = "";
    const numFmt = xfs[+c.getAttribute("s") || 0]?.getAttribute("numFmtId");
    const format = formats[numFmt] || "";
    // Only restore zero padding explicitly encoded in the source number format.
    const text =
      typeof value === "number" && /^0+$/.test(format)
        ? String(value).padStart(format.length, "0")
        : String(value);
    return {
      value,
      text,
      type,
      formula,
      format,
      numeric: typeof value === "number",
    };
  }
  return { zip, book, rels, styles, sheets, date1904, read, cell };
}

export function rowsOf(doc, wb) {
  const rows = all(doc, "row");
  if (rows.length > 50000)
    throw new Error(
      "Worksheet vượt quá 50.000 dòng. Vui lòng tách file theo kỳ.",
    );
  return rows.map((n) => ({
    number: +n.getAttribute("r"),
    node: n,
    cells: Object.fromEntries(
      all(n, "c").map((c) => [address(c.getAttribute("r")).col, wb.cell(c)]),
    ),
  }));
}
export function headerMap(row) {
  const map = new Map();
  for (const [col, cell] of Object.entries(row.cells)) {
    const key = normalize(cell.text);
    if (!key) continue;
    if (map.has(key))
      throw new Error(
        `Trùng tên cột “${cell.text}” tại dòng ${row.number}. Vui lòng sửa tiêu đề cột.`,
      );
    map.set(key, col);
  }
  return map;
}

export function setCell(doc, ref, value, { formula, cached, style } = {}) {
  const data = first(doc, "sheetData");
  const { row: rn, col } = address(ref);
  let row = Array.from(data.childNodes).find(
    (n) => n.nodeType === 1 && +n.getAttribute("r") === rn,
  );
  if (!row) {
    row = doc.createElementNS(NS, "row");
    row.setAttribute("r", rn);
    const next = Array.from(data.childNodes).find(
      (n) => n.nodeType === 1 && +n.getAttribute("r") > rn,
    );
    data.insertBefore(row, next || null);
  }
  let c = all(row, "c").find((c) => c.getAttribute("r") === ref);
  if (!c) {
    c = doc.createElementNS(NS, "c");
    c.setAttribute("r", ref);
    const next = all(row, "c").find(
      (c) => colNumber(address(c.getAttribute("r")).col) > colNumber(col),
    );
    row.insertBefore(c, next || null);
  }
  while (c.firstChild) c.removeChild(c.firstChild);
  c.removeAttribute("t");
  c.removeAttribute("cm");
  c.removeAttribute("vm");
  if (style !== undefined) c.setAttribute("s", String(style));
  const add = (tag, text) => {
    const n = doc.createElementNS(NS, tag);
    n.textContent = String(text);
    c.appendChild(n);
    return n;
  };
  if (formula) {
    if (typeof cached === "string") c.setAttribute("t", "str");
    add("f", formula);
    add("v", cached);
  } else if (typeof value === "number") {
    if (!Number.isFinite(value)) throw new Error(`Số không hợp lệ tại ${ref}.`);
    add("v", value);
  } else if (value !== "" && value !== null && value !== undefined) {
    c.setAttribute("t", "inlineStr");
    const is = add("is", "");
    const t = doc.createElementNS(NS, "t");
    t.setAttribute("xml:space", "preserve");
    t.textContent = String(value);
    is.appendChild(t);
  }
  return c;
}

export function cloneRow(doc, source, number) {
  const row = source.cloneNode(true);
  row.setAttribute("r", number);
  for (const c of all(row, "c")) {
    c.setAttribute("r", address(c.getAttribute("r")).col + number);
    while (c.firstChild) c.removeChild(c.firstChild);
    c.removeAttribute("t");
  }
  return row;
}
export function replaceRows(doc, start, end, rows) {
  const data = first(doc, "sheetData");
  for (const row of Array.from(data.childNodes))
    if (
      row.nodeType === 1 &&
      +row.getAttribute("r") >= start &&
      +row.getAttribute("r") <= end
    )
      data.removeChild(row);
  const next = Array.from(data.childNodes).find(
    (n) => n.nodeType === 1 && +n.getAttribute("r") > end,
  );
  for (const row of rows) data.insertBefore(row, next || null);
}
export function updateMerges(doc, refs) {
  let merges = first(doc, "mergeCells");
  if (!merges) {
    merges = doc.createElementNS(NS, "mergeCells");
    const after = first(doc, "pageMargins") || first(doc, "pageSetup");
    doc.documentElement.insertBefore(merges, after || null);
  }
  while (merges.firstChild) merges.removeChild(merges.firstChild);
  for (const ref of refs) {
    const m = doc.createElementNS(NS, "mergeCell");
    m.setAttribute("ref", ref);
    merges.appendChild(m);
  }
  merges.setAttribute("count", refs.length);
}
