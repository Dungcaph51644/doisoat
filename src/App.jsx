import { useEffect, useMemo, useRef, useState } from "react";
import {
  ArrowDownToLine,
  FileSpreadsheet,
  ShieldCheck,
  LayoutDashboard,
  WalletCards,
  CircleHelp,
  ChevronRight,
  CheckCircle2,
  AlertTriangle,
  CalendarDays,
  Search,
  X,
  FolderOpen,
  FileCheck2,
  Users,
  ReceiptText,
  SlidersHorizontal,
  Info,
  Save,
  Download,
  BriefcaseBusiness,
} from "lucide-react";
import ProactivePage from "./ProactivePage.jsx";
import DeveloperCredit from "./DeveloperCredit.jsx";
import { UploadCard, Metric as Stat, Workflow, ProcessingState, GroupSummary, ExportDock } from "./WorkspaceUI.jsx";
import DocumentInfoFields, { useDocumentInfo } from "./DocumentInfo.jsx";
import DraftStatus, { useAutoSave } from "./AutoSave.jsx";
import ExcludedFilters, { ExcludedPagination } from "./ExcludedFilters.jsx";
import { readReconciliationDraft, draftScope } from "./lib/drafts.js";
import { EMPTY_EXCLUDED_FILTERS, filterExcluded } from "./lib/excluded-filters.js";
import { useContractSelection, SelectionToolbar, SelectionHeader, SelectionCheckbox } from "./ContractSelection.jsx";
import { reconcile, summarizeCtv, ctvInfo, paymentWarnings, SOURCE_COLUMNS } from "./lib/reconcile.js";
import { exportFilename } from "./lib/export.js";
import { displayDate, formatMoney } from "./lib/vietnamese.js";
import { runExcel } from "./lib/worker-client.js";
import { readSetting, saveSetting, download } from "./lib/storage.js";
import { matchesTemplateCtv } from "./lib/template-payments.js";

const XLSX =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const localDate = (date) =>
  `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
function defaultPeriod() {
  const d = new Date();
  const end = new Date(
    d.getFullYear(),
    d.getMonth() - (d.getDate() < 21 ? 1 : 0),
    20,
  );
  return {
    start: localDate(new Date(end.getFullYear(), end.getMonth() - 1, 21)),
    end: localDate(end),
  };
}
function EmptyState() {
  return (
    <div className="empty">
      <div className="empty-icon">
        <FileSpreadsheet size={33} />
      </div>
      <h3>Bắt đầu kỳ đối soát mới</h3>
      <p>
        Tải file chiết khấu đại lý và chọn kỳ đối soát.
        <br />
        Dữ liệu sẽ xuất hiện ở đây để bạn kiểm tra.
      </p>
      <span>
        <ShieldCheck size={14} /> File của bạn được xử lý trên thiết bị
      </span>
    </div>
  );
}
function TemplatePaymentPicker({ group, candidates, onChoose, busy }) {
  const [choice, setChoice] = useState("");
  const matched = candidates.filter((candidate) => matchesTemplateCtv(group, candidate));
  const other = candidates.filter((candidate) => !matchesTemplateCtv(group, candidate));
  const selected = candidates.find((candidate) => candidate.id === choice);
  const option = (candidate) => (
    <option key={candidate.id} value={candidate.id}>
      {candidate.name} · {candidate.account || "Cần kiểm tra số TK"} · {candidate.holder || "Thiếu chủ TK"} · {candidate.bank || "Thiếu ngân hàng"}
    </option>
  );
  return (
    <div className="template-payment-picker">
      {candidates.length ? (
        <>
          <label>
            Chọn tài khoản từ mẫu
            <select aria-label="Chọn tài khoản từ mẫu" value={choice} disabled={busy} onChange={(event) => {
              const candidate = candidates.find((item) => item.id === event.target.value);
              setChoice(event.target.value);
              if (candidate) onChoose(candidate);
            }}>
              <option value="">{matched.length ? `${matched.length} tài khoản khớp CTV — chọn để điền nhanh` : "Chưa có tài khoản khớp — có thể chọn từ danh sách"}</option>
              {!!matched.length && <optgroup label="Khớp CTV">{matched.map(option)}</optgroup>}
              {!!other.length && <optgroup label="Tài khoản của CTV khác trong mẫu">{other.map(option)}</optgroup>}
            </select>
          </label>
          {selected && (
            <div className="template-payment-source">
              <p>Đã lấy từ {selected.sheet}, dòng {selected.sourceRow}. Kiểm tra bên dưới rồi bấm Lưu thông tin.</p>
              {!matchesTemplateCtv(group, selected) && <p className="template-payment-warning">Tài khoản này thuộc CTV {selected.name}. Kiểm tra đúng người nhận trước khi lưu.</p>}
              {selected.warnings.map((warning) => <p className="template-payment-warning" key={warning}>{warning}</p>)}
              <details><summary>Nội dung tài khoản trong mẫu</summary><pre>{selected.raw}</pre></details>
            </div>
          )}
        </>
      ) : <p>Mẫu hiện tại chưa có tài khoản trong HTT. Nhập và lưu thông tin bên dưới.</p>}
    </div>
  );
}

function useAnimatedDialog(onClose) {
  const ref = useRef(), timer = useRef();
  const [closing, setClosing] = useState(false);
  useEffect(() => {
    const dialog = ref.current;
    const previousFocus = document.activeElement;
    dialog.showModal();
    return () => {
      clearTimeout(timer.current);
      if (dialog.open) dialog.close();
      if (previousFocus?.isConnected) previousFocus.focus({ preventScroll: true });
    };
  }, []);
  const close = () => {
    if (closing) return;
    setClosing(true);
    timer.current = setTimeout(onClose, window.matchMedia("(prefers-reduced-motion: reduce)").matches ? 0 : 180);
  };
  const onKeyDown = (event) => {
    if (event.key !== "Tab") return;
    const controls = [...ref.current.querySelectorAll('button:not(:disabled), input:not(:disabled):not([hidden]), select:not(:disabled), summary, a[href], [tabindex="0"]')]
      .filter((element) => element.getClientRects().length > 0);
    const first = controls[0], last = controls.at(-1);
    if (!first) { event.preventDefault(); ref.current.focus(); }
    else if (event.shiftKey && document.activeElement === first) { event.preventDefault(); last.focus(); }
    else if (!event.shiftKey && document.activeElement === last) { event.preventDefault(); first.focus(); }
  };
  return { ref, close, closing, onKeyDown, onCancel: (event) => { event.preventDefault(); close(); } };
}
function PaymentEditor({ groups, payments, templatePayments, onSave, onClose, busy }) {
  const [draft, setDraft] = useState(payments);
  const [message, setMessage] = useState("");
  const modal = useAnimatedDialog(onClose);
  const allGroups = [
    ...groups,
    ...Object.entries(payments)
      .filter(([k]) => !groups.some((g) => g.key === k))
      .map(([key, p]) => ({
        key,
        name: p.name || key,
        phone: p.phone || "",
        total: null,
      })),
  ];
  function update(g, field, value) {
    setMessage("Có thay đổi chưa lưu");
    setDraft((prev) => ({
      ...prev,
      [g.key]: { ...prev[g.key], [field]: value, name: g.name, phone: g.phone },
    }));
  }
  return (
    <dialog ref={modal.ref} className={`modal${modal.closing ? " closing" : ""}`} onCancel={modal.onCancel} onKeyDown={modal.onKeyDown} aria-labelledby="payment-title">
      <div className="modal-top">
        <div>
          <div className="eyebrow">DANH BẠ CTV</div>
          <h2 id="payment-title">Thông tin thanh toán</h2>
          <p>Chọn tài khoản có sẵn trong mẫu hoặc nhập mới, rồi lưu dùng lại cho kỳ sau.</p>
        </div>
        <button
          className="icon-button"
          onClick={modal.close}
          aria-label="Đóng thông tin thanh toán"
        >
          <X size={21} />
        </button>
      </div>
      <form
        onSubmit={async (e) => {
          e.preventDefault();
          if (await onSave(draft)) setMessage("Đã lưu thông tin thanh toán");
        }}
      >
        <div className="payment-list">
          {allGroups.length ? (
            allGroups.map((g) => (
              <section className="payment-person" key={g.key}>
                <div className="person-title">
                  <span className="avatar">
                    {g.name.split(" ").slice(-1)[0].slice(0, 1)}
                  </span>
                  <div>
                    <h3>{g.name}</h3>
                    <p>
                      {g.phone || "Chưa có số điện thoại"}
                      {g.total !== null && ` · ${formatMoney(g.total)} đ`}
                    </p>
                  </div>
                </div>
                <TemplatePaymentPicker group={g} candidates={templatePayments} busy={busy}
                  onChoose={(candidate) => {
                    setDraft((previous) => ({ ...previous, [g.key]: {
                      ...previous[g.key], name: g.name, phone: g.phone,
                      account: candidate.account, holder: candidate.holder, bank: candidate.bank,
                    } }));
                    setMessage("Đã chọn tài khoản từ mẫu. Bấm Lưu thông tin để áp dụng.");
                  }} />
                <div className="payment-inputs">
                  <label>
                    Tên chủ tài khoản
                    <input
                      autoComplete="off" disabled={busy}
                      value={draft[g.key]?.holder || ""}
                      onChange={(e) => update(g, "holder", e.target.value)}
                      placeholder="VD: NGUYEN VAN AN"
                    />
                  </label>
                  <label>
                    Số tài khoản
                    <input
                      type="text" disabled={busy}
                      inputMode="numeric"
                      autoComplete="off"
                      value={draft[g.key]?.account || ""}
                      onChange={(e) => update(g, "account", e.target.value)}
                      placeholder="Nhập đúng cả số 0 đầu"
                    />
                  </label>
                  <label>
                    Ngân hàng
                    <input
                      autoComplete="off" disabled={busy}
                      value={draft[g.key]?.bank || ""}
                      onChange={(e) => update(g, "bank", e.target.value)}
                      placeholder="Tên ngân hàng / chi nhánh"
                    />
                  </label>
                </div>
              </section>
            ))
          ) : (
            <div className="empty small-empty">
              <Users size={30} />
              <p>Tải dữ liệu để hiển thị danh sách CTV cần thanh toán.</p>
            </div>
          )}
        </div>
        <div className="modal-bottom">
          <span role="status">
            {message || "Thông tin còn thiếu sẽ để trống trong Excel."}
          </span>
          <button
            type="submit"
            className="button primary"
            disabled={busy || !allGroups.length}
          >
            <Save size={16} />
            Lưu thông tin
          </button>
        </div>
      </form>
    </dialog>
  );
}
function Help({ onClose }) {
  const modal = useAnimatedDialog(onClose);
  return (
    <dialog className={`modal help-modal${modal.closing ? " closing" : ""}`} ref={modal.ref} onCancel={modal.onCancel} onKeyDown={modal.onKeyDown} aria-labelledby="help-title">
      <div className="modal-top">
        <h2 id="help-title">Hướng dẫn đối soát</h2>
        <button
          className="icon-button"
          onClick={modal.close}
          aria-label="Đóng hướng dẫn"
        >
          <X size={20} />
        </button>
      </div>
      <ol className="help-list">
        <li>
          <strong>Chọn file và mẫu.</strong> Tải bản Excel chiết khấu đại lý.
          Chọn mẫu gốc có các sheet Tổng_Hợp, HTT và dntt đang hiện. Mẫu sẽ được
          lưu lại trên trình duyệt.
        </li>
        <li>
          <strong>Chọn kỳ.</strong> Lọc theo “Ngày khách hàng TT HĐ”, lấy cả
          ngày đầu và ngày cuối, kể cả khi có giờ.
        </li>
        <li>
          <strong>Kiểm tra kết quả.</strong> Hoa hồng 0%, trống, “%” và 40% được
          loại mặc định; vẫn có thể tích chọn trong tab Bị loại để đưa vào đối soát.
          Dòng nghi trùng được giữ và cảnh báo. Số tiền lấy nguyên từ
          “Chiết khấu đại lý”.
        </li>
        <li>
          <strong>Cập nhật tài khoản.</strong> Chọn tài khoản CTV có sẵn trong mẫu
          HTT để điền nhanh hoặc nhập mới, rồi bấm Lưu thông tin. Thông tin còn
          thiếu được để trống khi xuất.
        </li>
        <li>
          <strong>Xuất biên bản.</strong> Chọn ngày lập giấy đề nghị. File xuất
          giữ các sheet lịch sử và cập nhật ba sheet hiện hành. HTT tổng hợp
          theo từng CTV; giấy đề nghị thanh toán ghi một dòng cho toàn kỳ.
        </li>
      </ol>
      <div className="help-note">
        <ShieldCheck size={19} />
        <p>
          File được xử lý trên thiết bị. Bản nháp tự lưu file nguồn, mẫu và lựa
          chọn trên trình duyệt này để tiếp tục kỳ đối soát. Hãy dùng “Sao lưu
          tài khoản” trước khi chuyển máy hoặc xóa dữ liệu trình duyệt.
        </p>
      </div>
      <div className="modal-bottom">
        <span>Không cần API hay tài khoản AI.</span>
        <button className="button primary" onClick={modal.close}>
          Đã hiểu
        </button>
      </div>
    </dialog>
  );
}

export default function App() {
  const documentInfo = useDocumentInfo();
  const [mode, setMode] = useState("ctv");
  const [source, setSource] = useState(null),
    [sourceName, setSourceName] = useState("");
  const [template, setTemplate] = useState(null),
    [payments, setPayments] = useState({});
  const [period, setPeriod] = useState(defaultPeriod),
    [requestDate, setRequestDate] = useState(() => localDate(new Date()));
  const [busy, setBusy] = useState("Đang đọc thiết lập đã lưu…"),
    [error, setError] = useState(""),
    [toast, setToast] = useState("");
  const [tab, setTab] = useState("details"),
    [search, setSearch] = useState(""),
    [page, setPage] = useState(1);
  const [paymentOpen, setPaymentOpen] = useState(false),
    [helpOpen, setHelpOpen] = useState(false);
  const restoreRef = useRef();
  const [sourceFile, setSourceFile] = useState(null);
  const [draftReady, setDraftReady] = useState(false), [restoredDraft, setRestoredDraft] = useState(false);
  const [choices, setChoices] = useState({});
  const [excludedFilters, setExcludedFilters] = useState(EMPTY_EXCLUDED_FILTERS);
  const [excludedPage, setExcludedPage] = useState(1);
  useEffect(() => {
    let alive = true;
    (async () => {
      try {
        const [saved, banks, draftRecord, workspace] = await Promise.all([
          readSetting("template"),
          readSetting("payments"),
          readSetting("ctv-draft"),
          readSetting("workspace-view"),
        ]);
        if (!alive) return;
        if (banks && alive) setPayments(banks);
        if (alive && ["ctv", "proactive"].includes(workspace?.data?.mode)) setMode(workspace.data.mode);
        let draft;
        try { draft = readReconciliationDraft(draftRecord, "ctv"); }
        catch (e) { if (alive) setError(e.message); }
        const selectedTemplate = draft ? draft.template : saved;
        if (selectedTemplate) {
          const info = await runExcel("template", { bytes: selectedTemplate.bytes });
          if (alive) setTemplate({ ...selectedTemplate, info });
        }
        if (draft) {
          const parsed = await runExcel("source", { bytes: draft.sourceFile.bytes });
          if (alive) {
            setSource(parsed); setSourceFile(draft.sourceFile); setSourceName(draft.sourceFile.name);
            setPeriod(draft.period); setRequestDate(draft.requestDate); setChoices(draft.choices);
            if (["details", "excluded", "warnings", "mapping"].includes(draft.view.tab)) setTab(draft.view.tab);
            setSearch(String(draft.view.search || ""));
            setExcludedFilters({ ...EMPTY_EXCLUDED_FILTERS, ...draft.view.excludedFilters });
            setRestoredDraft(true);
          }
        }
      } catch (e) {
        if (alive) setError(e.message);
      } finally {
        if (alive) { setBusy(""); setDraftReady(true); }
      }
    })();
    return () => {
      alive = false;
    };
  }, []);
  useEffect(() => {
    if (!toast) return;
    const timer = setTimeout(() => setToast(""), 7000);
    return () => clearTimeout(timer);
  }, [toast]);
  const computed = useMemo(() => {
    if (!source) return {};
    try {
      return { result: reconcile(source, period.start, period.end) };
    } catch (e) {
      return { periodError: e.message };
    }
  }, [source, period]);
  const { result, periodError } = computed;
  const selection = useContractSelection(result, summarizeCtv, true, {
    choices, onChange: setChoices, scope: draftScope(period),
  });
  const selectedResult = selection.result;
  const draftValue = useMemo(() => sourceFile ? {
    kind: "ctv", sourceFile, template: template ? { bytes: template.bytes, name: template.name, savedAt: template.savedAt } : null,
    period, requestDate, choices: selection.snapshot,
    view: { tab, search, excludedFilters },
  } : null, [sourceFile, template, period, requestDate, selection.snapshot, tab, search, excludedFilters]);
  const draft = useAutoSave("ctv-draft", draftValue, draftReady && !!sourceFile);
  const workspaceValue = useMemo(() => ({ mode }), [mode]);
  const workspaceDraft = useAutoSave("workspace-view", workspaceValue, draftReady);
  const excludedRows = useMemo(() => filterExcluded(result?.excluded || [], excludedFilters, "CTV"), [result, excludedFilters]);
  const excludedVisible = excludedRows.slice((excludedPage - 1) * 20, excludedPage * 20);
  useEffect(() => { setExcludedPage(1); }, [excludedFilters, source, period]);
  async function newSession() {
    setBusy("Đang bắt đầu phiên đối soát mới…");
    try {
      await workspaceDraft.flush();
      await draft.clear();
      setSource(null); setSourceFile(null); setSourceName(""); setChoices({});
      setPeriod(defaultPeriod()); setRequestDate(localDate(new Date()));
      setTab("details"); setSearch(""); setExcludedFilters(EMPTY_EXCLUDED_FILTERS);
      setRestoredDraft(false); setError("");
    } catch (e) { setError(e.message); }
    finally { setBusy(""); }
  }
  const review = useMemo(() => {
    if (!result) return null;
    const chosen = new Set(selectedResult?.included || []);
    const groups = new Map();
    for (const row of [...result.included, ...result.excluded.filter((r) => chosen.has(r))]) {
      if (!groups.has(row.key)) groups.set(row.key, {
        key: row.key, label: row.ctv, ...ctvInfo(row.ctv), records: [], total: 0,
      });
      const group = groups.get(row.key);
      group.records.push(row);
      group.total += row.amount ?? 0;
    }
    return { groups: [...groups.values()], included: [...groups.values()].flatMap((g) => g.records) };
  }, [result, selectedResult]);
  const manualCount = result?.excluded.filter(selection.isSelected).length || 0;
  const bankWarnings = useMemo(
    () => paymentWarnings(selectedResult?.groups || [], payments),
    [selectedResult, payments],
  );
  const rowWarnings = result
    ? [...result.included, ...result.excluded].flatMap((r) =>
        r.warnings.map((message) => ({
          sourceRow: r.sourceRow,
          contract: r.contract,
          message,
          excluded: result.excluded.some((x) => x.sourceRow === r.sourceRow),
        })),
      )
    : [];
  const warningCount = bankWarnings.length + rowWarnings.length;
  useEffect(() => {
    setPage(1);
  }, [tab, search, source, period]);
  async function upload(file, kind) {
    if (busy) return;
    setError("");
    if (!/\.xlsx$/i.test(file.name)) {
      setError(
        "Chỉ hỗ trợ file .xlsx. Vui lòng lưu lại file bằng định dạng Excel Workbook (.xlsx).",
      );
      return;
    }
    if (file.size > 25 * 1024 * 1024) {
      setError("File vượt quá 25 MB. Vui lòng tách dữ liệu theo kỳ.");
      return;
    }
    setBusy(
      kind === "source"
        ? "Đang đọc cột nguồn và kiểm tra hợp đồng…"
        : "Đang kiểm tra cấu trúc và lưu mẫu…",
    );
    try {
      const bytes = await file.arrayBuffer();
      if (kind === "source") {
        const parsed = await runExcel("source", { bytes });
        setSource(parsed);
        setSourceName(file.name);
        setSourceFile({ bytes, name: file.name }); setChoices({}); setRestoredDraft(false);
        setExcludedFilters(EMPTY_EXCLUDED_FILTERS); setSearch("");
        setTab("details");
        setToast(
          `Đã đọc ${parsed.records.length} hợp đồng từ sheet “${parsed.sheet}”.`,
        );
      } else {
        const info = await runExcel("template", { bytes });
        const saved = {
          bytes,
          name: file.name,
          savedAt: new Date().toISOString(),
        };
        await saveSetting("template", saved);
        setTemplate({ ...saved, info });
        setToast(
          `Đã kiểm tra và lưu mẫu.${info.templatePayments.length ? ` Có ${info.templatePayments.length} tài khoản CTV trong mẫu; mở Thông tin thanh toán để chọn.` : " Lần sau bạn chỉ cần tải file dữ liệu mới."}`,
        );
      }
    } catch (e) {
      setError(e.message);
    } finally {
      setBusy("");
    }
  }
  async function exportFile() {
    if (!canExport) return;
    setError("");
    setBusy("Đang tạo biên bản từ bản sao mẫu Excel…");
    try {
      const info = await documentInfo.persist();
      const data = await runExcel("export", {
        template: template.bytes,
        result: selectedResult,
        payments,
        requestDate,
        documentInfo: info,
      });
      download(data, exportFilename(result.start, result.end), XLSX);
      setToast(
        `Đã xuất ${selectedResult.included.length} hợp đồng, ${formatMoney(selectedResult.total)} đồng.${bankWarnings.length ? ` ${bankWarnings.length} CTV còn thiếu thông tin thanh toán; các ô tương ứng được để trống.` : ""}`,
      );
    } catch (e) {
      setError(e.message);
    } finally {
      setBusy("");
    }
  }
  async function savePayments(next) {
    setBusy("Đang lưu thông tin thanh toán…");
    try {
      await saveSetting("payments", next);
      setPayments(next);
      setToast("Đã lưu thông tin thanh toán trên trình duyệt.");
      return true;
    } catch (e) {
      setError(e.message);
      return false;
    } finally {
      setBusy("");
    }
  }
  async function restore(file) {
    if (!file) return;
    try {
      if (file.size > 2 * 1024 * 1024)
        throw new Error("File sao lưu vượt quá 2 MB.");
      const data = JSON.parse(await file.text());
      if (
        data.version !== 1 ||
        !data.payments ||
        typeof data.payments !== "object" ||
        Array.isArray(data.payments)
      )
        throw new Error("File sao lưu tài khoản không hợp lệ.");
      const cleaned = {};
      for (const [k, p] of Object.entries(data.payments)) {
        if (
          ["__proto__", "constructor", "prototype"].includes(k) ||
          !p ||
          typeof p !== "object"
        )
          throw new Error("File sao lưu có nội dung không hợp lệ.");
        cleaned[k] = Object.fromEntries(
          ["name", "phone", "holder", "account", "bank"].map((f) => {
            if (p[f] !== undefined && typeof p[f] !== "string")
              throw new Error("Các trường tài khoản phải là văn bản.");
            return [f, String(p[f] || "").slice(0, 500)];
          }),
        );
      }
      await savePayments({ ...payments, ...cleaned });
    } catch (e) {
      setError(e.message);
    } finally {
      if (restoreRef.current) restoreRef.current.value = "";
    }
  }
  const filtered =
    review?.included.filter(
      (r) =>
        !search ||
        [r.ctv, r.customer, r.tax, r.contract]
          .join(" ")
          .toLocaleLowerCase("vi")
          .includes(search.toLocaleLowerCase("vi")),
    ) || [];
  const pageSize = 20,
    maxPage = Math.max(1, Math.ceil(filtered.length / pageSize));
  const visible = filtered.slice((page - 1) * pageSize, page * pageSize);
  useEffect(() => {
    setPage((current) => Math.min(current, maxPage));
  }, [maxPage]);
  const canExport =
    selectedResult?.included.length > 0 &&
    !selectedResult.invalidAmounts.length &&
    !!template &&
    !!requestDate &&
    documentInfo.ready && documentInfo.complete && !documentInfo.saving &&
    !busy;
  const exportHint = busy ? "Đang xử lý, vui lòng chờ…" : !source ? "Tải dữ liệu đại lý để bắt đầu" : periodError ? "Kiểm tra lại kỳ đối soát" :
    !selection.count ? "Tích chọn hợp đồng cần xuất" : selectedResult?.invalidAmounts.length ? "Kiểm tra số tiền của hợp đồng đã chọn" :
    !template ? "Chọn mẫu biên bản để xuất" : !documentInfo.complete ? "Điền người lập và kế toán phụ trách" :
    !requestDate ? "Chọn ngày lập đề nghị thanh toán" : "Đã sẵn sàng xuất biên bản theo mẫu";
  function goToStep(step) {
    const target = document.getElementById({ files: "ctv-setup", period: "ctv-period", review: "ctv-review", export: "ctv-export" }[step]);
    target?.scrollIntoView({ behavior: window.matchMedia("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth", block: "start" });
    const control = step === "review" ? document.querySelector('#ctv-main [role="tab"][aria-selected="true"]') : target?.querySelector("input:not([hidden]), button:not(:disabled)");
    control?.focus({ preventScroll: true });
  }
  return (
    <div className="app-shell">
      <a className="skip-link" href={mode === "ctv" ? "#ctv-main" : "#proactive-main"}>Đến nội dung chính</a>
      <aside className="sidebar" aria-label="Không gian làm việc">
        <a className="brand" href="/" onClick={(e) => e.preventDefault()}>
          <div className="brand-icon">
            <ReceiptText size={25} />
          </div>
          <div>
            đối soát<span>QUẢN TRỊ TÀI CHÍNH</span>
          </div>
        </a>
        <div className="nav-label">KHÔNG GIAN LÀM VIỆC</div>
        <nav aria-label="Điều hướng chính">
          <button
            className={`nav-item ${mode === "ctv" ? "active" : ""}`}
            aria-current={mode === "ctv" ? "page" : undefined}
            onClick={() => {
              setMode("ctv");
              setPaymentOpen(false);
              setHelpOpen(false);
            }}
          >
            <LayoutDashboard size={18} />
            Lập biên bản
            {mode === "ctv" && <span className="nav-selected" />}
          </button>
          <button
            className={`nav-item proactive-nav ${mode === "proactive" ? "active" : ""}`}
            aria-current={mode === "proactive" ? "page" : undefined}
            onClick={() => {
              setMode("proactive");
              setPaymentOpen(false);
              setHelpOpen(false);
            }}
          >
            <BriefcaseBusiness size={18} />
            Khách hàng chủ động
            {mode === "proactive" && <span className="nav-selected" />}
          </button>
          <button
            className="nav-item"
            onClick={() =>
              mode === "ctv"
                ? setPaymentOpen(true)
                : document
                    .getElementById("proactive-payment")
                    ?.scrollIntoView({ behavior: matchMedia("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth" })
            }
          >
            <WalletCards size={18} />
            Thông tin thanh toán
          </button>
          <button
            className="nav-item"
            onClick={() => {
              if (mode === "ctv") setHelpOpen(true);
              else {
                const rules = document.getElementById("proactive-rules");
                rules?.setAttribute("open", "");
                rules?.scrollIntoView({ behavior: matchMedia("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth" });
              }
            }}
          >
            <CircleHelp size={18} />
            Hướng dẫn sử dụng
          </button>
        </nav>
        <div className="sidebar-bottom">
          <div className="privacy-card">
            <ShieldCheck size={22} />
            <h4>Dữ liệu ở lại máy bạn</h4>
            <p>
              Đọc và xuất Excel ngay trên trình duyệt. Không gửi file lên máy
              chủ.
            </p>
          </div>
          <span className="app-version">
            KHÔNG GIAN ĐỐI SOÁT <span>v2.0</span>
          </span>
        </div>
      </aside>
      <div className="main-shell" hidden={mode !== "ctv"}>
        <header className="topbar">
          <div>
            Không gian làm việc
            <ChevronRight size={13} />
            <strong>Đối soát hoa hồng</strong>
          </div>
          <span>
            <span className="status-dot" />
            Xử lý trên thiết bị
          </span>
        </header>
        <main id="ctv-main" tabIndex={-1}>
          <div className="page-header">
            <div>
              <div className="eyebrow">ĐỐI SOÁT HÀNG THÁNG</div>
              <h1>Đối soát hoa hồng CTV</h1>
              <p>
                Từ dữ liệu đại lý đến biên bản thanh toán, theo đúng mẫu của
                bạn.
              </p>
            </div>
            <button
              className="button primary export-top"
              disabled={!canExport}
              onClick={exportFile}
            >
              <ArrowDownToLine size={18} />
              Xuất biên bản Excel
            </button>
          </div>
          <Workflow source={source} template={template} result={result} canExport={canExport} busy={!!busy} onStep={goToStep} />
          {sourceFile && <DraftStatus draft={draft} profile={documentInfo.draft} workspace={workspaceDraft} restored={restoredDraft}
            kind="CTV" busy={!!busy} onNew={newSession} />}
          {error && (
            <div className="notice error" role="alert">
              <AlertTriangle size={19} />
              <div>
                <strong>Chưa thể hoàn tất thao tác</strong>
                <p>{error}</p>
              </div>
              <button
                className="icon-button"
                onClick={() => setError("")}
                aria-label="Đóng thông báo lỗi"
              >
                <X size={17} />
              </button>
            </div>
          )}
          {toast && (
            <div className="toast" role="status">
              <CheckCircle2 size={19} />
              <span>{toast}</span>
              <button
                className="icon-button"
                onClick={() => setToast("")}
                aria-label="Đóng thông báo"
              >
                <X size={16} />
              </button>
            </div>
          )}
          <section className="panel setup-panel" id="ctv-setup">
            <div className="section-heading">
              <div>
                <span className="section-number">01</span>
                <h2>Chuẩn bị đối soát</h2>
              </div>
              <span className="section-note">File Excel .xlsx</span>
            </div>
            <div className="uploads">
              <UploadCard
                title="Dữ liệu chiết khấu đại lý"
                description="File khách hàng, hợp đồng và hoa hồng"
                value={
                  source
                    ? { name: sourceName, count: source.records.length }
                    : null
                }
                kind="source"
                onFile={(f) => upload(f, "source")}
                busy={!!busy}
              />
              <UploadCard
                title="Mẫu biên bản đối soát"
                description="Tải mẫu trống có sẵn hoặc chọn mẫu của bạn"
                value={template}
                kind="template"
                onFile={(f) => upload(f, "template")}
                busy={!!busy}
              />
            </div>
            <div className="period-bar" id="ctv-period">
              <div className="period-title">
                <CalendarDays size={18} />
                <div>
                  <strong>Kỳ đối soát</strong>
                  <span>Theo ngày khách hàng TT HĐ</span>
                </div>
              </div>
              <label>
                Từ ngày
                <input
                  aria-label="Ngày bắt đầu"
                  type="date"
                  value={period.start}
                  onChange={(e) =>
                    setPeriod({ ...period, start: e.target.value })
                  }
                  disabled={!!busy}
                />
              </label>
              <span className="date-divider">—</span>
              <label>
                Đến ngày
                <input
                  aria-label="Ngày kết thúc"
                  type="date"
                  value={period.end}
                  onChange={(e) =>
                    setPeriod({ ...period, end: e.target.value })
                  }
                  disabled={!!busy}
                />
              </label>
              <span className="inclusive-note">
                <Info size={14} />
                Bao gồm cả ngày đầu và ngày cuối
              </span>
            </div>
            {periodError && (
              <p role="alert" className="field-error">
                {periodError}
              </p>
            )}
          </section>
          <div className="results-heading" id="ctv-review">
            <div>
              <span className="section-number">02</span>
              <h2>Kiểm tra & đối chiếu</h2>
              {result && (
                <span className="period-pill">
                  {displayDate(period.start)} – {displayDate(period.end)}
                </span>
              )}
            </div>
            {source && (
              <button
                className="text-button"
                onClick={() => {
                  setTab("mapping");
                  setSearch("");
                }}
              >
                <SlidersHorizontal size={15} />
                Ánh xạ dữ liệu
              </button>
            )}
          </div>
          <div className="stats">
            <Stat
              title="Hợp đồng đã chọn"
              value={selectedResult ? selectedResult.included.length : "—"}
              unit="hợp đồng"
              icon={FileCheck2}
            />
            <Stat
              title="Cộng tác viên"
              value={selectedResult ? selectedResult.groups.length : "—"}
              unit="CTV"
              icon={Users}
            />
            <Stat
              title="Dòng bị loại"
              value={result ? result.excluded.length : "—"}
              unit="dòng"
              icon={FolderOpen}
            />
            <Stat
              title="Tổng chiết khấu gốc"
              value={selectedResult ? formatMoney(selectedResult.total) : "—"}
              unit="đ"
              icon={WalletCards}
              primary
            />
          </div>
          {result && warningCount > 0 && (
            <div className="notice warning">
              <AlertTriangle size={18} />
              <div>
                <strong>
                  {bankWarnings.length
                    ? `${bankWarnings.length} CTV chưa đủ thông tin thanh toán`
                    : "Có dữ liệu cần kiểm tra"}
                </strong>
                <p>
                  {rowWarnings.length
                    ? `${rowWarnings.length} cảnh báo dữ liệu. `
                    : ""}
                  Các dòng nghi trùng vẫn được giữ. Ô tài khoản chưa có sẽ để
                  trống khi xuất.
                </p>
              </div>
              <button
                className="text-button"
                onClick={() =>
                  bankWarnings.length
                    ? setPaymentOpen(true)
                    : setTab("warnings")
                }
              >
                {bankWarnings.length ? "Cập nhật tài khoản" : "Xem cảnh báo"}
                <ChevronRight size={16} />
              </button>
            </div>
          )}
          {selection.error && <div role="alert" className="notice error">{selection.error}</div>}
          {selectedResult?.invalidAmounts.length > 0 && (
            <div role="alert" className="notice error">
              <AlertTriangle size={18} />
              <p>
                {selectedResult.invalidAmounts.length} dòng đang chọn thiếu chiết khấu hợp lệ.
                Sửa file nguồn hoặc bỏ tích các dòng này trước khi xuất.
              </p>
            </div>
          )}
          {manualCount > 0 && <div className="notice proactive-info">
            <Info size={18} />
            <p>Đang đưa thêm <strong>{manualCount} hợp đồng từ mục Bị loại</strong> vào đối soát theo lựa chọn của bạn. Lý do chỉ hiển thị trên web, không ghi vào Excel.</p>
          </div>}
          <div className="review-layout">
            <section className="panel data-panel">
              <div className="table-toolbar">
                <div
                  className="tabs"
                  role="tablist"
                  aria-label="Dữ liệu đối soát"
                  onKeyDown={(event) => {
                    const keys = ["details", "excluded", "warnings", "mapping"];
                    const current = keys.indexOf(tab);
                    const next = event.key === "ArrowRight" ? (current + 1) % keys.length : event.key === "ArrowLeft" ? (current + keys.length - 1) % keys.length : event.key === "Home" ? 0 : event.key === "End" ? keys.length - 1 : -1;
                    if (next < 0) return;
                    event.preventDefault(); setTab(keys[next]);
                    document.getElementById(`ctv-tab-${keys[next]}`)?.focus();
                  }}
                >
                  {[
                    ["details", "Chi tiết hợp đồng", review?.included.length],
                    ["excluded", "Bị loại", result?.excluded.length],
                    ["warnings", "Cảnh báo", warningCount],
                    ["mapping", "Ánh xạ", null],
                  ].map(([key, label, count]) => (
                    <button
                      key={key}
                      role="tab"
                      id={`ctv-tab-${key}`}
                      aria-controls="ctv-data-panel"
                      tabIndex={tab === key ? 0 : -1}
                      aria-selected={tab === key}
                      className={tab === key ? "selected" : ""}
                      onClick={() => setTab(key)}
                    >
                      {label}
                      {count !== undefined && count !== null && (
                        <span
                          className={
                            key === "warnings" && count ? "amber-count" : ""
                          }
                        >
                          {count}
                        </span>
                      )}
                    </button>
                  ))}
                </div>
              </div>
              {result && ["details", "excluded"].includes(tab) && <p className="table-scroll-hint"><span aria-hidden="true">↔</span> Cuộn ngang để xem đầy đủ hợp đồng và số tiền.</p>}
              <div key={tab} className="tab-content" role="tabpanel" id="ctv-data-panel" aria-labelledby={`ctv-tab-${tab}`} tabIndex={0}>
              {!result ? (
                <EmptyState />
              ) : tab === "details" ? (
                <>
                  <div className="table-subbar">
                    <span>
                      {filtered.length} hợp đồng
                      {search ? " phù hợp tìm kiếm" : " · Đã gom theo CTV"}
                    </span>
                    <label className="search">
                      <Search size={15} />
                      <input
                        aria-label="Tìm hợp đồng"
                        placeholder="Tìm tên, MST, số hợp đồng…"
                        value={search}
                        onChange={(e) => setSearch(e.target.value)}
                      />
                    </label>
                  </div>
                  <SelectionToolbar selection={selection} rows={selection.rows} busy={!!busy} />
                  <div className="table-scroll" role="region" aria-label="Bảng hợp đồng CTV" tabIndex={0}>
                    <table className="details-table">
                      <thead>
                        <tr>
                          <SelectionHeader selection={selection} rows={filtered} busy={!!busy} />
                          <th className="index-col">STT</th>
                          <th>Cộng tác viên</th>
                          <th>Khách hàng / Mã số thuế</th>
                          <th>Hợp đồng / Ngày thanh toán</th>
                          <th className="right">Hoa hồng</th>
                          <th className="right">Chiết khấu gốc</th>
                        </tr>
                      </thead>
                      <tbody>
                        {visible.map((r, i) => {
                          const firstInGroup =
                            i === 0 || visible[i - 1].key !== r.key;
                          const length = visible.filter(
                            (x) => x.key === r.key,
                          ).length;
                          const group = review.groups.find(
                            (g) => g.key === r.key,
                          );
                          return (
                            <tr key={`${r.sourceSheet}:${r.sourceRow}`} data-selected={selection.isSelected(r)}>
                              <td className="selection-col">
                                <SelectionCheckbox aria-label={`Chọn hợp đồng ${r.contract || "chưa có số"}, dòng ${r.sourceRow}`}
                                  checked={selection.isSelected(r)} disabled={!!busy}
                                  onChange={(event) => selection.choose([r], event.target.checked)} />
                              </td>
                              <td className="muted center">
                                {(page - 1) * pageSize + i + 1}
                              </td>
                              {firstInGroup && (
                                <td rowSpan={length} className="ctv-cell">
                                  <strong>{group.name}</strong>
                                  <span>{group.phone || "Chưa có SĐT"}</span>
                                  <small>
                                    {length} hợp đồng
                                    {length !== group.records.length
                                      ? " trên trang"
                                      : ""}
                                  </small>
                                </td>
                              )}
                              <td>
                                <span className="customer-name">
                                  {r.customer || "Chưa có tên khách hàng"}
                                </span>
                                <code>{r.tax || "Thiếu MST"}</code>
                                {!!r.reasons?.length && <span className="manual-selection-label" title={r.reasons.join("\n")}>Chọn thêm từ Bị loại</span>}
                                {r.warnings.length > 0 && (
                                  <button
                                    className="inline-warning"
                                    title={r.warnings.join("\n")}
                                    onClick={() => setTab("warnings")}
                                  >
                                    <AlertTriangle size={12} />
                                    Cần kiểm tra
                                  </button>
                                )}
                              </td>
                              <td>
                                <span className="contract-no">
                                  {r.contract || "Chưa có số hợp đồng"}
                                </span>
                                <span className="cell-secondary">
                                  {displayDate(r.paidAt)}{" "}
                                  <span className="source-row">
                                    · Dòng {r.sourceRow}
                                  </span>
                                </span>
                              </td>
                              <td className="right">
                                <span className="rate-badge">
                                  {r.rate === null ? r.rawRate || "(trống)" : new Intl.NumberFormat("vi-VN", {
                                    style: "percent",
                                    maximumFractionDigits: 2,
                                  }).format(r.rate)}
                                </span>
                              </td>
                              <td className="right money">
                                {r.amount === null
                                  ? "Chưa có"
                                  : formatMoney(r.amount)}
                              </td>
                            </tr>
                          );
                        })}
                        {!visible.length && (
                          <tr>
                            <td colSpan="7" className="no-results">
                              Không có hợp đồng phù hợp.
                            </td>
                          </tr>
                        )}
                      </tbody>
                      <tfoot>
                        <tr>
                          <td colSpan="6">
                            Tổng đã chọn{" "}
                            <span>{selection.count} hợp đồng</span>
                          </td>
                          <td className="right">
                            {selectedResult ? formatMoney(selectedResult.total) : "—"} đ
                          </td>
                        </tr>
                      </tfoot>
                    </table>
                  </div>
                  <div className="table-footer">
                    <span>Chiết khấu gốc cũng là số tiền thanh toán.</span>
                    <div>
                      <button
                        disabled={page <= 1}
                        className="text-button"
                        onClick={() => setPage(page - 1)}
                      >
                        Trước
                      </button>
                      <span>
                        {page}/{maxPage}
                      </span>
                      <button
                        disabled={page >= maxPage}
                        className="text-button"
                        onClick={() => setPage(page + 1)}
                      >
                        Sau
                      </button>
                    </div>
                  </div>
                </>
              ) : tab === "excluded" ? (
                <>
                <SelectionToolbar selection={selection} rows={selection.rows} busy={!!busy} />
                <ExcludedFilters rows={result.excluded} filters={excludedFilters} onChange={setExcludedFilters}
                  count={excludedRows.length} kind="CTV" busy={!!busy} />
                <p className="mapping-footnote">Các dòng dưới đây mặc định không chọn. Tích vào dòng cần đưa vào đối soát; lý do loại chỉ hiển thị trên web, không ghi vào file Excel xuất.</p>
                <div className="table-scroll" role="region" aria-label="Bảng hợp đồng bị loại CTV" tabIndex={0}>
                  <table className="excluded-table">
                    <thead>
                      <tr>
                        <SelectionHeader selection={selection} rows={excludedRows} busy={!!busy} />
                        <th>Dòng nguồn</th>
                        <th>Nguồn / Đại lý, CTV</th>
                        <th>Khách hàng / Hợp đồng</th>
                        <th>Hoa hồng</th>
                        <th>Lý do loại</th>
                      </tr>
                    </thead>
                    <tbody>
                      {excludedVisible.map((r) => {
                        const origin = ctvInfo(r.ctv);
                        return (
                        <tr key={r.sourceRow} data-selected={selection.isSelected(r)}>
                          <td className="selection-col">
                            <SelectionCheckbox aria-label={`Chọn hợp đồng bị loại ${r.contract || "chưa có số"}, dòng ${r.sourceRow}`}
                              checked={selection.isSelected(r)} disabled={!!busy}
                              onChange={(event) => selection.choose([r], event.target.checked)} />
                          </td>
                          <td>{r.sourceRow}</td>
                          <td>
                            <span className="customer-name">{r.ctv ? origin.name : "Chưa có tên nguồn"}</span>
                            {origin.phone && <span className="cell-secondary">{origin.phone}</span>}
                          </td>
                          <td>
                            {selection.isSelected(r) && <strong className="manual-selection-label">Đã chọn vào đối soát</strong>}
                            <span className="customer-name">{r.customer}</span>
                            <code>{r.contract}</code>
                          </td>
                          <td>{r.rawRate || "(trống)"}</td>
                          <td>
                            {r.reasons.map((v) => (
                              <div key={v} className="excluded-reason">
                                {v}
                              </div>
                            ))}
                          </td>
                        </tr>
                        );
                      })}
                      {!excludedRows.length && (
                        <tr>
                            <td colSpan="6" className="no-results">
                            {result.excluded.length ? "Không có dòng phù hợp bộ lọc." : "Không có dòng bị loại."}
                          </td>
                        </tr>
                      )}
                    </tbody>
                  </table>
                </div>
                <ExcludedPagination page={excludedPage} onPage={setExcludedPage} count={excludedRows.length} kind="CTV" />
                </>
              ) : tab === "warnings" ? (
                <div className="warnings-list">
                  {bankWarnings.map((w) => (
                    <div className="warning-item" key={w.key}>
                      <WalletCards size={18} />
                      <div>
                        <strong>{w.name}</strong>
                        <p>{w.message}. Các ô tương ứng sẽ để trống.</p>
                      </div>
                      <button
                        className="text-button"
                        onClick={() => setPaymentOpen(true)}
                      >
                        Cập nhật
                      </button>
                    </div>
                  ))}
                  {rowWarnings.map((w, i) => (
                    <div className="warning-item" key={i}>
                      <AlertTriangle size={18} />
                      <div>
                        <strong>
                          Dòng {w.sourceRow}{" "}
                          {w.excluded
                            ? "· Đã loại theo quy tắc"
                            : "· Được giữ trong đối soát"}
                        </strong>
                        <p>{w.message}</p>
                        <code>{w.contract}</code>
                      </div>
                    </div>
                  ))}
                  {!warningCount && (
                    <div className="empty small-empty">
                      <CheckCircle2 size={30} />
                      <h3>Không có cảnh báo</h3>
                      <p>Dữ liệu và thông tin tài khoản đã đủ.</p>
                    </div>
                  )}
                </div>
              ) : (
                <div className="mapping">
                  <div className="mapping-note">
                    <Info size={18} />
                    <p>
                      Đọc theo <strong>tên tiêu đề</strong>, không cố định vị
                      trí cột. Sheet nguồn: <strong>{source.sheet}</strong>,
                      dòng tiêu đề {source.headerRow}.
                    </p>
                  </div>
                  <table>
                    <thead>
                      <tr>
                        <th>Cột nguồn</th>
                        <th>Vị trí thực tế</th>
                        <th>Trường trong biên bản</th>
                      </tr>
                    </thead>
                    <tbody>
                      {Object.entries(SOURCE_COLUMNS).map(([key, label]) => (
                        <tr key={key}>
                          <td>{label}</td>
                          <td>
                            <code>{source.mapping[key].col || "Không có"}</code>
                          </td>
                          <td>
                            {
                              {
                                ctv: "Tên CTV",
                                customer: "Tên khách hàng",
                                tax: "Mã số thuế khách hàng",
                                contract: "Số hợp đồng",
                                package: "Gói dịch vụ",
                                actual: "Giá trị thực hợp đồng",
                                contractValue: "Giá trị hợp đồng",
                                integration: "Phí khởi tạo",
                                design: "Phí thiết kế mẫu hoá đơn",
                                rate: "Hoa hồng",
                                amount: "Chiết khấu + Tổng tiền thanh toán",
                                paidAt: "Ngày khách thanh toán + Lọc kỳ",
                              }[key]
                            }
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                  <p className="mapping-footnote">
                    Doanh thu tính hoa hồng = Giá trị thực hợp đồng − Phí khởi
                    tạo − Phí chênh − Phí thiết kế mẫu hóa đơn. Phí trống được
                    tính là 0; phí chênh, các khoản khác và ghi chú không có cột
                    nguồn nên để trống. Chiết khấu và số tiền thanh toán vẫn lấy
                    nguyên từ “Chiết khấu đại lý”, không sử dụng “Thực nhận HH
                    ĐL/CTV”.
                  </p>
                </div>
              )}
              </div>
            </section>
            <aside className="summary-aside">
              <section className="panel ctv-summary">
                <div className="aside-heading">
                  <h3>Tổng theo CTV</h3>
                  <Users size={17} />
                </div>
                {selectedResult?.groups.length ? (
                  selectedResult.groups.map((g, i) => (
                    <GroupSummary group={g} index={i} key={g.key} />
                  ))
                ) : (
                  <p className="aside-empty">Chưa chọn hợp đồng để xuất.</p>
                )}
                <div className="summary-total">
                  <span>Tổng thanh toán</span>
                  <strong>{selectedResult ? formatMoney(selectedResult.total) : "—"} đ</strong>
                </div>
              </section>
              <section className="panel export-card" id="ctv-export">
                <div className="aside-heading">
                  <h3>Hoàn tất biên bản</h3>
                  <ReceiptText size={17} />
                </div>
                <DocumentInfoFields controller={documentInfo} kind="CTV" disabled={!!busy} />
                <label>
                  Ngày lập đề nghị thanh toán
                  <input
                    aria-label="Ngày lập giấy đề nghị thanh toán"
                    type="date"
                    value={requestDate}
                    onChange={(e) => setRequestDate(e.target.value)}
                    disabled={!!busy}
                  />
                </label>
                <p>
                  <FileSpreadsheet size={15} />
                  {template
                    ? "Xuất từ bản sao mẫu đã lưu"
                    : "Chọn mẫu biên bản để xuất file"}
                </p>
                <button
                  className="button primary"
                  disabled={!canExport}
                  onClick={exportFile}
                >
                  <Download size={17} />
                  Xuất file .xlsx
                </button>
                <span className="export-hint">
                  {exportHint}
                </span>
              </section>
            </aside>
          </div>
          <footer className="page-footer">
            <span>
              <ShieldCheck size={14} />
              Không gửi dữ liệu lên máy chủ
            </span>
            <div>
              <button
                className="text-button"
                disabled={!Object.keys(payments).length}
                onClick={() =>
                  download(
                    JSON.stringify(
                      {
                        version: 1,
                        exportedAt: new Date().toISOString(),
                        payments,
                      },
                      null,
                      2,
                    ),
                    `Tai_khoan_CTV_${localDate(new Date())}.json`,
                    "application/json",
                  )
                }
              >
                Sao lưu tài khoản
              </button>
              <span>·</span>
              <button
                className="text-button"
                disabled={!!busy}
                onClick={() => restoreRef.current.click()}
              >
                Khôi phục tài khoản
              </button>
              <input
                type="file"
                ref={restoreRef}
                accept=".json"
                aria-label="Khôi phục tài khoản"
                hidden
                onChange={(e) => restore(e.target.files[0])}
              />
            </div>
          </footer>
          <DeveloperCredit />
        </main>
        <ExportDock canExport={canExport} busy={!!busy} onExport={exportFile} total={selectedResult?.total} count={selection.count} hint={exportHint} label="Xuất Excel" />
      </div>
      <ProactivePage active={mode === "proactive"} documentInfo={documentInfo} workspaceDraft={workspaceDraft} />
      {busy && mode === "ctv" && (
        <ProcessingState message={busy} />
      )}
      {paymentOpen && (
        <PaymentEditor
          groups={review?.groups || []}
          payments={payments}
          templatePayments={template?.info.templatePayments || []}
          busy={!!busy}
          onSave={savePayments}
          onClose={() => setPaymentOpen(false)}
        />
      )}
      {helpOpen && <Help onClose={() => setHelpOpen(false)} />}
    </div>
  );
}
