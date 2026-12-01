import { Search, X } from "lucide-react";
import { excludedOrigin, EMPTY_EXCLUDED_FILTERS } from "./lib/excluded-filters.js";

export default function ExcludedFilters({ rows, filters, onChange, count, kind, busy }) {
  const sources = [...new Set(rows.map((row) => excludedOrigin(row, kind)))];
  const reasons = [...new Set(rows.flatMap((row) => row.reasons))];
  const update = (key, value) => onChange((previous) => ({ ...previous, [key]: value }));
  return (
    <div className="excluded-filters">
      <label className="search"><Search size={15} />
        <input aria-label={`Tìm hợp đồng bị loại ${kind}`} value={filters.query}
          placeholder="Tìm nguồn, khách hàng, MST, hợp đồng…" disabled={busy}
          onChange={(e) => update("query", e.target.value)} />
      </label>
      <label>Nguồn
        <select aria-label={`Nguồn bị loại ${kind}`} value={filters.source} disabled={busy}
          onChange={(e) => update("source", e.target.value)}>
          <option value="">Tất cả nguồn</option>
          {filters.source && !sources.some((source) => JSON.stringify(source) === filters.source) &&
            <option value={filters.source}>Nguồn đã chọn (không có trong kỳ này)</option>}
          {sources.map((source) => <option key={JSON.stringify(source)} value={JSON.stringify(source)}>{source.replace(/\n/g, " · ") || "Chưa có tên nguồn"}</option>)}
        </select>
      </label>
      <label>Lý do loại
        <select aria-label={`Lý do loại ${kind}`} value={filters.reason} disabled={busy}
          onChange={(e) => update("reason", e.target.value)}>
          <option value="">Tất cả lý do</option>
          {filters.reason && !reasons.includes(filters.reason) &&
            <option value={filters.reason}>{filters.reason} (không có trong kỳ này)</option>}
          {reasons.map((reason) => <option key={reason} value={reason}>{reason}</option>)}
        </select>
      </label>
      <button className="text-button" type="button" disabled={busy || !Object.values(filters).some(Boolean)}
        onClick={() => onChange(EMPTY_EXCLUDED_FILTERS)}><X size={14} />Xóa bộ lọc</button>
      <span className="excluded-count" role="status">Hiển thị {count}/{rows.length} dòng bị loại</span>
    </div>
  );
}

export function ExcludedPagination({ page, onPage, count, kind }) {
  const pages = Math.max(1, Math.ceil(count / 20));
  return <div className="table-footer">
    <span>Lọc chỉ thay đổi bảng đang xem; giữ nguyên hợp đồng đã tích.</span>
    <div>
      <button type="button" className="text-button" aria-label={`Trang bị loại trước ${kind}`} disabled={page <= 1} onClick={() => onPage(page - 1)}>Trước</button>
      <span>{page}/{pages}</span>
      <button type="button" className="text-button" aria-label={`Trang bị loại sau ${kind}`} disabled={page >= pages} onClick={() => onPage(page + 1)}>Sau</button>
    </div>
  </div>;
}
