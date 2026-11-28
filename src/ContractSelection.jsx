import { useEffect, useMemo, useRef, useState } from "react";
import { contractRowId, selectedReconciliation } from "./lib/selection.js";

export function useContractSelection(result, summarize, includeExcluded = false) {
  const [state, setState] = useState({ scope: null, omitted: new Set() });
  const rows = useMemo(() => result
    ? includeExcluded ? [...result.included, ...result.excluded] : result.included
    : [], [result, includeExcluded]);
  const initialOmitted = useMemo(() => new Set(
    includeExcluded ? (result?.excluded || []).map(contractRowId) : [],
  ), [result, includeExcluded]);
  // A new file or reconciliation period starts with all eligible rows selected.
  // Search, pagination, payment changes and switching modules keep the selection.
  const omitted = useMemo(
    () => (state.scope === result ? state.omitted : initialOmitted),
    [state, result, initialOmitted],
  );
  const computed = useMemo(() => {
    try {
      return { result: selectedReconciliation(result, omitted, summarize, includeExcluded) };
    } catch (error) {
      return { error: error.message };
    }
  }, [result, omitted, summarize, includeExcluded]);
  function choose(rows, checked) {
    setState((previous) => {
      const next = new Set(previous.scope === result ? previous.omitted : initialOmitted);
      for (const row of rows) {
        if (checked) next.delete(contractRowId(row));
        else next.add(contractRowId(row));
      }
      return { scope: result, omitted: next };
    });
  }
  const isSelected = (row) => !omitted.has(contractRowId(row));
  return {
    result: computed.result,
    error: computed.error,
    count: rows.length - omitted.size,
    rows,
    includeExcluded,
    isSelected,
    choose,
  };
}

export function SelectionCheckbox({ mixed = false, ...props }) {
  const ref = useRef();
  useEffect(() => {
    ref.current.indeterminate = mixed;
  }, [mixed]);
  return (
    <input {...props} ref={ref} type="checkbox" className="contract-checkbox" />
  );
}

export function SelectionToolbar({ selection, rows, busy }) {
  return (
    <div className="selection-toolbar">
      <div>
        <strong role="status">
          Đã chọn {selection.count}/{rows.length} hợp đồng để xuất
        </strong>
        <span>
          Tổng tiền chỉ tính các dòng được tích. Tìm kiếm không thay đổi lựa chọn.
          {selection.includeExcluded && " Chọn tất cả bao gồm cả các dòng Bị loại."}
        </span>
      </div>
      <div className="selection-actions">
        <button
          className="text-button"
          disabled={busy || selection.count === rows.length}
          onClick={() => selection.choose(rows, true)}
        >
          Chọn tất cả
        </button>
        <button
          className="text-button"
          disabled={busy || !selection.count}
          onClick={() => selection.choose(rows, false)}
        >
          Bỏ chọn tất cả
        </button>
      </div>
    </div>
  );
}

export function SelectionHeader({ selection, rows, busy }) {
  const selected = rows.filter(selection.isSelected).length;
  return (
    <th className="selection-col">
      <SelectionCheckbox
        aria-label="Chọn tất cả hợp đồng trong kết quả đang lọc"
        title="Chọn/bỏ chọn toàn bộ kết quả đang lọc, gồm các trang khác"
        checked={!!rows.length && selected === rows.length}
        mixed={selected > 0 && selected < rows.length}
        disabled={busy || !rows.length}
        onChange={(event) => selection.choose(rows, event.target.checked)}
      />
    </th>
  );
}
