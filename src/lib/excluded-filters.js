export const EMPTY_EXCLUDED_FILTERS = { query: "", source: "", reason: "" };
const folded = (text) => String(text || "").normalize("NFD")
  .replace(/[\u0300-\u036f]/g, "").replace(/đ/g, "d").replace(/Đ/g, "D")
  .toLocaleLowerCase("vi").trim().replace(/\s+/g, " ");
export const excludedOrigin = (row, kind) => String(kind === "CTV" ? row.ctv || "" : row.source || "");
export function filterExcluded(rows, filters, kind) {
  const query = folded(filters.query);
  return rows.filter((row) => {
    const source = excludedOrigin(row, kind);
    return (!filters.source || JSON.stringify(source) === filters.source) &&
      (!filters.reason || row.reasons.includes(filters.reason)) &&
      (!query || folded([source, row.customer, row.tax, row.contract, row.rawRate,
        row.sourceRow, ...row.reasons].join(" ")).includes(query));
  });
}
