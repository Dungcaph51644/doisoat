import { useEffect, useMemo, useRef, useState } from "react";
import DeveloperCredit from "./DeveloperCredit.jsx";
import { UploadCard, Metric, Workflow, ProcessingState, ExportDock } from "./WorkspaceUI.jsx";
import DocumentInfoFields from "./DocumentInfo.jsx";
import DraftStatus, { useAutoSave } from "./AutoSave.jsx";
import ExcludedFilters, { ExcludedPagination } from "./ExcludedFilters.jsx";
import { readReconciliationDraft, draftScope } from "./lib/drafts.js";
import { EMPTY_EXCLUDED_FILTERS, filterExcluded } from "./lib/excluded-filters.js";
import { useContractSelection, SelectionToolbar, SelectionHeader, SelectionCheckbox } from "./ContractSelection.jsx";
import {
  AlertTriangle,
  ArrowDownToLine,
  CalendarDays,
  CheckCircle2,
  ChevronRight,
  FileCheck2,
  FileSpreadsheet,
  FolderOpen,
  Info,
  Save,
  Search,
  ShieldCheck,
  WalletCards,
  X,
} from "lucide-react";
import { runExcel } from "./lib/worker-client.js";
import { readSetting, saveSetting, download } from "./lib/storage.js";
import {
  PROACTIVE_COLUMNS,
  reconcileProactive,
  compareProactiveTemplate,
  proactiveFilename,
} from "./lib/proactive.js";
import { displayDate, formatMoney } from "./lib/vietnamese.js";

const dateString = (d) =>
  `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
const defaultPeriod = () => {
  const d = new Date(),
    end = new Date(
      d.getFullYear(),
      d.getMonth() - (d.getDate() < 21 ? 1 : 0),
      20,
    );
  return {
    start: dateString(new Date(end.getFullYear(), end.getMonth() - 1, 21)),
    end: dateString(end),
  };
};
const emptyPayment = { holder: "", account: "", bank: "" };
const paymentLabels = {
  holder: "Tên chủ tài khoản",
  account: "Số tài khoản",
  bank: "Ngân hàng",
};
const money = (n) => (n == null ? "Chưa có" : formatMoney(n));

export default function ProactivePage({ active, documentInfo, workspaceDraft }) {
  const [source, setSource] = useState(null),
    [sourceName, setSourceName] = useState(""),
    [template, setTemplate] = useState(null);
  const [period, setPeriod] = useState(defaultPeriod),
    [requestDate, setRequestDate] = useState(() => dateString(new Date()));
  const [payment, setPayment] = useState(emptyPayment),
    [dirty, setDirty] = useState(false);
  const [busy, setBusy] = useState("Đang đọc mẫu chủ động đã lưu…"),
    [error, setError] = useState(""),
    [toast, setToast] = useState("");
  const [tab, setTab] = useState("details"),
    [search, setSearch] = useState(""),
    [page, setPage] = useState(1);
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
        const [saved, bank, draftRecord] = await Promise.all([
          readSetting("proactive-template"),
          readSetting("proactive-payment"),
          readSetting("proactive-draft"),
        ]);
        if (!alive) return;
        if (alive && bank) setPayment({ ...emptyPayment, ...bank });
        let draft;
        try { draft = readReconciliationDraft(draftRecord, "proactive"); }
        catch (e) { if (alive) setError(e.message); }
        const selectedTemplate = draft ? draft.template : saved;
        if (selectedTemplate) {
          const info = await runExcel("proactive-template", {
            bytes: selectedTemplate.bytes,
          });
          if (alive) setTemplate({ ...selectedTemplate, info });
        }
        if (draft) {
          const parsed = await runExcel("proactive-source", { bytes: draft.sourceFile.bytes });
          if (alive) {
            setSource(parsed); setSourceFile(draft.sourceFile); setSourceName(draft.sourceFile.name);
            setPeriod(draft.period); setRequestDate(draft.requestDate); setChoices(draft.choices);
            if (["details", "excluded", "warnings", "comparison", "mapping"].includes(draft.view.tab)) setTab(draft.view.tab);
            setSearch(String(draft.view.search || ""));
            setExcludedFilters({ ...EMPTY_EXCLUDED_FILTERS, ...draft.view.excludedFilters });
            if (draft.payment) {
              setPayment({ ...emptyPayment, ...draft.payment }); setDirty(!!draft.paymentDirty);
            }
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
    const id = setTimeout(() => setToast(""), 7000);
    return () => clearTimeout(id);
  }, [toast]);
  useEffect(() => {
    setPage(1);
  }, [tab, search, source, period]);
  const computed = useMemo(() => {
    if (!source) return {};
    try {
      return { result: reconcileProactive(source, period.start, period.end) };
    } catch (e) {
      return { periodError: e.message };
    }
  }, [source, period]);
  const { result, periodError } = computed;
  const selection = useContractSelection(result, reconcileProactive, false, {
    choices, onChange: setChoices, scope: draftScope(period),
  });
  const selectedResult = selection.result;
  const draftValue = useMemo(() => sourceFile ? {
    kind: "proactive", sourceFile, template: template ? { bytes: template.bytes, name: template.name, savedAt: template.savedAt } : null,
    period, requestDate, choices: selection.snapshot, payment, paymentDirty: dirty,
    view: { tab, search, excludedFilters },
  } : null, [sourceFile, template, period, requestDate, selection.snapshot, payment, dirty, tab, search, excludedFilters]);
  const draft = useAutoSave("proactive-draft", draftValue, draftReady && !!sourceFile);
  const excludedRows = useMemo(() => filterExcluded(result?.excluded || [], excludedFilters, "chủ động"), [result, excludedFilters]);
  const excludedVisible = excludedRows.slice((excludedPage - 1) * 20, excludedPage * 20);
  useEffect(() => { setExcludedPage(1); }, [excludedFilters, source, period]);
  async function newSession() {
    setBusy("Đang bắt đầu phiên chủ động mới…");
    try {
      await workspaceDraft.flush();
      await draft.clear();
      setSource(null); setSourceFile(null); setSourceName(""); setChoices({});
      setPeriod(defaultPeriod()); setRequestDate(dateString(new Date()));
      setTab("details"); setSearch(""); setExcludedFilters(EMPTY_EXCLUDED_FILTERS);
      const saved = await readSetting("proactive-payment");
      setPayment({ ...emptyPayment, ...saved }); setDirty(false);
      setRestoredDraft(false); setError("");
    } catch (e) { setError(e.message); }
    finally { setBusy(""); }
  }
  const comparison = useMemo(
    () => compareProactiveTemplate(result, template?.info),
    [result, template],
  );
  const missingPayment = Object.entries(paymentLabels)
    .filter(([k]) => !String(payment[k] || "").trim())
    .map(([, label]) => label);
  const rowWarnings = result
    ? [...result.included, ...result.excluded].flatMap((r) =>
        r.warnings.map((message) => ({
          sourceRow: r.sourceRow,
          contract: r.contract,
          message,
        })),
      )
    : [];
  const warningCount = missingPayment.length + rowWarnings.length;
  const diffCount = comparison
    ? comparison.onlyInTemplate.length +
      comparison.onlyInSource.length +
      comparison.changed.length
    : 0;
  const visibleRows =
    result?.included.filter(
      (r) =>
        !search ||
        [r.customer, r.tax, r.contract, r.package]
          .join(" ")
          .toLocaleLowerCase("vi")
          .includes(search.toLocaleLowerCase("vi")),
    ) || [];
  const pageCount = Math.max(1, Math.ceil(visibleRows.length / 20)),
    visible = visibleRows.slice((page - 1) * 20, page * 20);
  const canExport =
    !!template &&
    !!selectedResult?.included.length &&
    !selectedResult.invalidRows.length &&
    !!requestDate &&
    documentInfo.ready && documentInfo.complete && !documentInfo.saving &&
    !busy;
  async function upload(file, kind) {
    if (busy) return;
    setError("");
    if (!/\.xlsx$/i.test(file.name) || file.size > 25 * 1024 * 1024) {
      setError("Chọn file .xlsx có dung lượng tối đa 25 MB.");
      return;
    }
    setBusy(
      kind === "source"
        ? "Đang đọc thống kê doanh thu chủ động…"
        : "Đang kiểm tra và lưu mẫu chủ động…",
    );
    try {
      const bytes = await file.arrayBuffer();
      if (kind === "source") {
        const parsed = await runExcel("proactive-source", { bytes });
        setSource(parsed);
        setSourceName(file.name);
        setSourceFile({ bytes, name: file.name }); setChoices({}); setRestoredDraft(false);
        setExcludedFilters(EMPTY_EXCLUDED_FILTERS); setSearch("");
        setTab("details");
        setToast(
          `Đã đọc ${parsed.records.length} hợp đồng từ sheet “${parsed.sheet}”.`,
        );
      } else {
        const info = await runExcel("proactive-template", { bytes });
        const saved = {
          bytes,
          name: file.name,
          savedAt: new Date().toISOString(),
        };
        await saveSetting("proactive-template", saved);
        setTemplate({ ...saved, info });
        setToast("Đã lưu mẫu chủ động riêng để dùng lại vào kỳ sau.");
      }
    } catch (e) {
      setError(e.message);
    } finally {
      setBusy("");
    }
  }
  async function savePayment(next = payment) {
    setError("");
    setBusy("Đang lưu tài khoản chủ động…");
    try {
      const cleaned = Object.fromEntries(
        Object.keys(paymentLabels).map((k) => [
          k,
          String(next[k] || "").trim(),
        ]),
      );
      await saveSetting("proactive-payment", cleaned);
      setPayment(cleaned);
      setDirty(false);
      setToast("Đã lưu tài khoản cho mục khách hàng chủ động.");
    } catch (e) {
      setError(e.message);
    } finally {
      setBusy("");
    }
  }
  async function exportFile() {
    if (!canExport) return;
    setError("");
    setBusy("Đang tạo biên bản khách hàng chủ động…");
    try {
      const info = await documentInfo.persist();
      const data = await runExcel("proactive-export", {
        template: template.bytes,
        result: selectedResult,
        payment,
        requestDate,
        documentInfo: info,
      });
      download(
        data,
        proactiveFilename(result.start, result.end),
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
      setToast(
        `Đã xuất ${selectedResult.included.length} hợp đồng chủ động, ${formatMoney(selectedResult.total)} đồng.${missingPayment.length ? " Thông tin tài khoản còn thiếu được để trống." : ""}`,
      );
    } catch (e) {
      setError(e.message);
    } finally {
      setBusy("");
    }
  }
  async function restore(file) {
    if (!file) return;
    try {
      if (file.size > 100000)
        throw new Error("File sao lưu tài khoản vượt giới hạn 100 KB.");
      const data = JSON.parse(await file.text());
      if (
        data.kind !== "proactive-payment" ||
        data.version !== 1 ||
        !data.payment ||
        Object.keys(paymentLabels).some(
          (k) => typeof data.payment[k] !== "string",
        )
      )
        throw new Error(
          "Đây không phải bản sao lưu tài khoản chủ động hợp lệ.",
        );
      await savePayment(data.payment);
    } catch (e) {
      setError(e.message);
    } finally {
      restoreRef.current.value = "";
    }
  }
  const scrollPayment = () =>
    document
      .getElementById("proactive-payment")
      ?.scrollIntoView({ behavior: matchMedia("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth", block: "start" });
  const tabs = [
    ["details", "Chi tiết", result?.included.length],
    ["excluded", "Bị loại", result?.excluded.length],
    ["warnings", "Cảnh báo", warningCount],
    ["comparison", "Đối chiếu mẫu", diffCount],
    ["mapping", "Ánh xạ", null],
  ];
  const onTabKeyDown = (event, index) => {
    const next = event.key === "ArrowRight" ? (index + 1) % tabs.length
      : event.key === "ArrowLeft" ? (index - 1 + tabs.length) % tabs.length
        : event.key === "Home" ? 0 : event.key === "End" ? tabs.length - 1 : null;
    if (next === null) return;
    event.preventDefault();
    setTab(tabs[next][0]);
    event.currentTarget.parentElement.querySelectorAll('[role="tab"]')[next]?.focus();
  };
  const exportHint = busy ? "Đang xử lý, vui lòng chờ…" : !source ? "Tải file thống kê doanh thu để bắt đầu"
    : periodError ? periodError
      : !template ? "Chọn mẫu biên bản chủ động để xuất"
        : !selection.count ? "Tích chọn ít nhất một hợp đồng để xuất"
          : selectedResult?.invalidRows.length ? "Kiểm tra các dòng đang chọn thiếu hoặc sai tiền/doanh thu"
            : !requestDate ? "Chọn ngày lập giấy đề nghị thanh toán"
              : !documentInfo.ready ? "Đang tải thông tin người lập và người ký"
                : !documentInfo.complete ? "Điền nhân viên kinh doanh và kế toán phụ trách"
                  : documentInfo.saving ? "Đang lưu thông tin người lập và người ký"
                    : `${selection.count} hợp đồng đã chọn · Sẵn sàng xuất Excel`;
  return (
    <div className="main-shell proactive-page" hidden={!active}>
      <header className="topbar">
        <div>
          Không gian làm việc
          <ChevronRight size={13} />
          <strong>Khách hàng chủ động</strong>
        </div>
        <span>
          <span className="status-dot" />
          Xử lý trên thiết bị
        </span>
      </header>
      <main id="proactive-main" tabIndex={-1}>
        <div className="page-header">
          <div>
            <div className="eyebrow">ĐỐI SOÁT HÀNG THÁNG</div>
            <h1>Đối soát khách hàng chủ động</h1>
            <p>
              Đọc thống kê doanh thu, đối chiếu hoa hồng khách hàng và xuất theo
              mẫu chủ động.
            </p>
          </div>
          <button
            className="button primary export-top"
            disabled={!canExport}
            onClick={exportFile}
          >
            <ArrowDownToLine size={18} />
            Xuất biên bản chủ động
          </button>
        </div>
        <Workflow source={source} template={template} result={result} canExport={canExport} busy={!!busy}
          onStep={(step) => {
            const target = document.getElementById({ files: "proactive-setup", period: "proactive-period", review: "proactive-results", export: "proactive-export" }[step]);
            target?.scrollIntoView({ behavior: matchMedia("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth", block: "start" });
            const control = step === "review" ? document.querySelector('#proactive-main [role="tab"][aria-selected="true"]') : target?.querySelector("input:not([hidden]), button:not(:disabled)");
            control?.focus({ preventScroll: true });
          }} />
        {sourceFile && <DraftStatus draft={draft} profile={documentInfo.draft} workspace={workspaceDraft} restored={restoredDraft}
          kind="chủ động" busy={!!busy} onNew={newSession} />}
        {error && (
          <div className="notice error" role="alert">
            <AlertTriangle size={19} />
            <div>
              <strong>Chưa thể hoàn tất thao tác</strong>
              <p>{error}</p>
            </div>
            <button
              className="icon-button"
              aria-label="Đóng lỗi chủ động"
              onClick={() => setError("")}
            >
              <X size={17} />
            </button>
          </div>
        )}
        {toast && (
          <div className="toast" role="status">
            <CheckCircle2 size={18} />
            <span>{toast}</span>
            <button
              className="icon-button"
              aria-label="Đóng thông báo chủ động"
              onClick={() => setToast("")}
            >
              <X size={16} />
            </button>
          </div>
        )}
        <section id="proactive-setup" className="panel setup-panel">
          <div className="section-heading">
            <div>
              <span className="section-number">01</span>
              <h2>Chuẩn bị đối soát chủ động</h2>
            </div>
            <span className="section-note">Mẫu và tài khoản lưu riêng</span>
          </div>
          <div className="uploads">
            <UploadCard
              title="Thống kê doanh thu — chủ động"
              description="File có cột Hoa hồng khách hàng"
              value={
                source
                  ? { name: sourceName, count: source.records.length }
                  : null
              }
              onFile={(f) => upload(f, "source")}
              busy={!!busy}
              kind="source"
            />
            <UploadCard
              title="Mẫu biên bản chủ động"
              description="Tải mẫu trống có sẵn hoặc chọn mẫu của bạn"
              value={template}
              onFile={(f) => upload(f, "template")}
              busy={!!busy}
              kind="template"
              templateKind="proactive"
            />
          </div>
          <div className="period-bar" id="proactive-period">
            <div className="period-title">
              <CalendarDays size={18} />
              <div>
                <strong>Kỳ đối soát</strong>
                <span>Theo ngày khách hàng thanh toán hợp đồng</span>
              </div>
            </div>
            <label>
              Từ ngày
              <input
                type="date"
                aria-label="Ngày bắt đầu chủ động"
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
                type="date"
                aria-label="Ngày kết thúc chủ động"
                value={period.end}
                onChange={(e) => setPeriod({ ...period, end: e.target.value })}
                disabled={!!busy}
              />
            </label>
          </div>
          {periodError && (
            <p className="field-error" role="alert">
              {periodError}
            </p>
          )}
        </section>
        <details id="proactive-rules" className="panel proactive-rules">
          <summary>
            <Info size={16} />
            Quy tắc và ánh xạ chủ động
          </summary>
          <div>
            <p>
              Chọn nguồn “Chủ động”, lọc ngày thanh toán trong kỳ (bao gồm hai
              ngày biên), loại hoa hồng khách hàng 0%, trống, chỉ ghi “%” hoặc
              không hợp lệ.
            </p>
            <p>
              <strong>
                Hoa hồng khách hàng → tỷ lệ. Chiết khấu khách hàng → số tiền
                thanh toán.
              </strong>{" "}
              Doanh thu tính hoa hồng = Giá trị thực hợp đồng − Phí tích hợp
              phần mềm − Phí thiết kế mẫu hóa đơn. Phí trống tính là 0. Không
              dùng “Doanh thu thực tế” đã trừ chiết khấu làm cơ sở.
            </p>
            <p>
              Không áp dụng quy tắc loại hoa hồng đại lý 40% cho mục này. Hợp
              đồng nghi trùng được giữ và cảnh báo. File xuất lấy dữ liệu nguồn
              trong kỳ; dữ liệu cũ trong mẫu được thay bằng kết quả mới. Giấy đề
              nghị chỉ ghi một dòng “TT hoa hồng chủ động kỳ …”.
            </p>
            <p>
              Tài khoản để trống nếu chưa nhập. Có thể xem và chọn dùng tài
              khoản có sẵn trong mẫu tại phần thông tin thanh toán. Tài khoản
              được lưu riêng theo trình duyệt và địa chỉ website.
            </p>
          </div>
        </details>
        <div id="proactive-results" className="results-heading">
          <div>
            <span className="section-number">02</span>
            <h2>Kiểm tra & đối chiếu</h2>
            {result && (
              <span className="period-pill">
                {displayDate(period.start)} – {displayDate(period.end)}
              </span>
            )}
          </div>
        </div>
        <div className="stats">
          {[
            [
              "Hợp đồng đã chọn",
              selectedResult?.included.length ?? "—",
              "hợp đồng",
              FileCheck2,
            ],
            [
              "Doanh thu tính hoa hồng",
              selectedResult?.revenueTotal ?? "—",
              "đ",
              FileSpreadsheet,
            ],
            [
              "Dòng bị loại",
              result?.excluded.length ?? "—",
              "dòng",
              FolderOpen,
            ],
            [
              "Hoa hồng chủ động",
              selectedResult?.total ?? "—",
              "đ",
              WalletCards,
            ],
          ].map(([label, value, unit, Icon], i) => (
            <Metric key={label} title={label} value={value} unit={unit} icon={Icon} primary={i === 3} />
          ))}
        </div>
        {selection.error && <div role="alert" className="notice error">{selection.error}</div>}
        {selectedResult?.invalidRows.length > 0 && (
          <div className="notice error" role="alert">
            <AlertTriangle size={18} />
            <p>
              {selectedResult.invalidRows.length} dòng đang chọn thiếu hoặc sai tiền/doanh thu.
              Sửa file nguồn hoặc bỏ tích các dòng này trước khi xuất.
            </p>
          </div>
        )}
        {result &&
          comparison &&
          (diffCount > 0 || comparison.difference !== 0) && (
            <div className="notice proactive-info">
              <Info size={18} />
              <div>
                <strong>Dữ liệu nguồn khác biên bản mẫu</strong>
                <p>
                  Mẫu: {formatMoney(template.info.total)} đ · Nguồn trong kỳ:{" "}
                  {formatMoney(result.total)} đ · Chênh lệch:{" "}
                  {formatMoney(comparison.difference)} đ.
                </p>
              </div>
              <button
                className="text-button"
                onClick={() => setTab("comparison")}
              >
                Xem đối chiếu
                <ChevronRight size={15} />
              </button>
            </div>
          )}
        {result && missingPayment.length > 0 && (
          <div className="notice warning">
            <AlertTriangle size={18} />
            <div>
              <strong>Thông tin thanh toán còn thiếu</strong>
              <p>
                {missingPayment.join(", ")}. Các ô tương ứng sẽ để trống khi
                xuất.
              </p>
            </div>
            <button className="text-button" onClick={scrollPayment}>
              Cập nhật tài khoản
              <ChevronRight size={15} />
            </button>
          </div>
        )}
        <section className="panel data-panel proactive-data">
          <div className="table-toolbar">
            <div className="tabs" role="tablist" aria-label="Dữ liệu chủ động">
              {tabs.map(([key, label, count], index) => (
                <button
                  key={key}
                  id={`proactive-tab-${key}`}
                  role="tab"
                  aria-selected={tab === key}
                  aria-controls="proactive-tabpanel"
                  tabIndex={tab === key ? 0 : -1}
                  className={tab === key ? "selected" : ""}
                  onClick={() => setTab(key)}
                  onKeyDown={(event) => onTabKeyDown(event, index)}
                >
                  {label}
                  {count != null && <span>{count}</span>}
                </button>
              ))}
            </div>
          </div>
          {result && ["details", "excluded", "comparison"].includes(tab) && <p className="table-scroll-hint"><span aria-hidden="true">↔</span> Cuộn ngang để xem đầy đủ hợp đồng và số tiền.</p>}
          <div key={tab} id="proactive-tabpanel" className="tab-content" role="tabpanel" aria-labelledby={`proactive-tab-${tab}`} tabIndex={0}>
          {!result ? (
            <div className="empty">
              <div className="empty-icon">
                <FileSpreadsheet size={33} />
              </div>
              <h3>Tải dữ liệu khách hàng chủ động</h3>
              <p>
                Chọn file thống kê doanh thu và mẫu biên bản.
                <br />
                Kết quả sẽ hiển thị để bạn kiểm tra trước khi xuất.
              </p>
            </div>
          ) : tab === "details" ? (
            <>
              <div className="table-subbar">
                <span>
                  {visibleRows.length} hợp đồng · Từ sheet “{source.sheet}”
                </span>
                <label className="search">
                  <Search size={15} />
                  <input
                    aria-label="Tìm hợp đồng chủ động"
                    placeholder="Tên khách hàng, MST, hợp đồng…"
                    value={search}
                    onChange={(e) => setSearch(e.target.value)}
                  />
                </label>
              </div>
              <SelectionToolbar selection={selection} rows={result.included} busy={!!busy} />
              <div className="table-scroll" tabIndex={0} role="region" aria-label="Bảng hợp đồng chủ động, cuộn ngang để xem đầy đủ">
                <table className="proactive-table">
                  <thead>
                    <tr>
                      <SelectionHeader selection={selection} rows={visibleRows} busy={!!busy} />
                      <th>STT</th>
                      <th>Khách hàng / MST</th>
                      <th>Hợp đồng / Gói dịch vụ</th>
                      <th>Ngày thanh toán</th>
                      <th className="right">Giá trị thực HĐ</th>
                      <th className="right">Doanh thu tính HH</th>
                      <th className="right">Hoa hồng KH</th>
                      <th className="right">Chiết khấu KH</th>
                    </tr>
                  </thead>
                  <tbody>
                    {visible.map((r, i) => (
                      <tr key={`${r.sourceSheet}:${r.sourceRow}`} data-selected={selection.isSelected(r)}>
                        <td className="selection-col">
                          <SelectionCheckbox aria-label={`Chọn hợp đồng ${r.contract || "chưa có số"}, dòng ${r.sourceRow}`}
                            checked={selection.isSelected(r)} disabled={!!busy}
                            onChange={(event) => selection.choose([r], event.target.checked)} />
                        </td>
                        <td>{(page - 1) * 20 + i + 1}</td>
                        <td>
                          <span className="customer-name">
                            {r.customer || "Thiếu tên khách hàng"}
                          </span>
                          <code>{r.tax || "Thiếu MST"}</code>
                          {r.warnings.length > 0 && (
                            <button
                              className="inline-warning"
                              onClick={() => setTab("warnings")}
                            >
                              <AlertTriangle size={12} />
                              Cần kiểm tra
                            </button>
                          )}
                        </td>
                        <td>
                          <span className="contract-no">
                            {r.contract || "Thiếu số hợp đồng"}
                          </span>
                          <span className="cell-secondary">
                            {r.package || "Chưa có gói dịch vụ"}
                          </span>
                          <span className="source-row">
                            Dòng nguồn {r.sourceRow}
                          </span>
                        </td>
                        <td>{displayDate(r.paidAt)}</td>
                        <td className="right">{money(r.actual)}</td>
                        <td className="right">{money(r.revenue)}</td>
                        <td className="right">
                          <span className="rate-badge">
                            {new Intl.NumberFormat("vi-VN", {
                              style: "percent",
                              maximumFractionDigits: 2,
                            }).format(r.rate)}
                          </span>
                        </td>
                        <td className="right money">{money(r.amount)}</td>
                      </tr>
                    ))}
                    {!visible.length && (
                      <tr>
                        <td colSpan="9" className="no-results">
                          Không có hợp đồng phù hợp.
                        </td>
                      </tr>
                    )}
                  </tbody>
                  <tfoot>
                    <tr>
                      <td colSpan="5">
                        Tổng đã chọn · {selection.count} hợp đồng
                      </td>
                      <td className="right">
                        {selectedResult ? formatMoney(selectedResult.actualTotal) : "—"}
                      </td>
                      <td className="right">
                        {selectedResult ? formatMoney(selectedResult.revenueTotal) : "—"}
                      </td>
                      <td />
                      <td className="right">{selectedResult ? formatMoney(selectedResult.total) : "—"}</td>
                    </tr>
                  </tfoot>
                </table>
              </div>
              <div className="table-footer">
                <span>
                  Số tiền thanh toán lấy nguyên từ Chiết khấu khách hàng.
                </span>
                <div>
                  <button
                    className="text-button"
                    disabled={page <= 1}
                    onClick={() => setPage(page - 1)}
                  >
                    Trước
                  </button>
                  <span>
                    {page}/{pageCount}
                  </span>
                  <button
                    className="text-button"
                    disabled={page >= pageCount}
                    onClick={() => setPage(page + 1)}
                  >
                    Sau
                  </button>
                </div>
              </div>
            </>
          ) : tab === "excluded" ? (
            <>
            <ExcludedFilters rows={result.excluded} filters={excludedFilters} onChange={setExcludedFilters}
              count={excludedRows.length} kind="chủ động" busy={!!busy} />
            <div className="table-scroll" tabIndex={0} role="region" aria-label="Bảng hợp đồng chủ động bị loại, cuộn ngang để xem đầy đủ">
              <table className="excluded-table">
                <thead>
                  <tr>
                    <th>Dòng nguồn</th>
                    <th>Khách hàng / Hợp đồng</th>
                    <th>Nguồn</th>
                    <th>Hoa hồng KH</th>
                    <th>Lý do loại</th>
                  </tr>
                </thead>
                <tbody>
                  {excludedVisible.map((r) => (
                    <tr key={r.sourceRow}>
                      <td>{r.sourceRow}</td>
                      <td>
                        <span className="customer-name">{r.customer}</span>
                        <code>{r.contract}</code>
                      </td>
                      <td>{r.source || "(trống)"}</td>
                      <td>{r.rawRate || "(trống)"}</td>
                      <td>
                        {r.reasons.map((reason) => (
                          <p className="excluded-reason" key={reason}>
                            {reason}
                          </p>
                        ))}
                      </td>
                    </tr>
                  ))}
                  {!excludedRows.length && (
                    <tr>
                      <td colSpan="5" className="no-results">
                        {result.excluded.length ? "Không có dòng phù hợp bộ lọc." : "Không có dòng bị loại."}
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
            <ExcludedPagination page={excludedPage} onPage={setExcludedPage} count={excludedRows.length} kind="chủ động" />
            </>
          ) : tab === "warnings" ? (
            <div className="warnings-list">
              {missingPayment.map((label) => (
                <div className="warning-item" key={label}>
                  <WalletCards size={18} />
                  <div>
                    <strong>Thiếu {label.toLocaleLowerCase("vi")}</strong>
                    <p>Thông tin tương ứng để trống khi xuất.</p>
                  </div>
                  <button className="text-button" onClick={scrollPayment}>
                    Cập nhật
                  </button>
                </div>
              ))}
              {rowWarnings.map((w, i) => (
                <div className="warning-item" key={i}>
                  <AlertTriangle size={18} />
                  <div>
                    <strong>Dòng nguồn {w.sourceRow}</strong>
                    <p>{w.message}</p>
                    <code>{w.contract}</code>
                  </div>
                </div>
              ))}
              {!warningCount && (
                <div className="empty small-empty">
                  <CheckCircle2 size={25} />
                  <p>Không có cảnh báo dữ liệu hoặc tài khoản.</p>
                </div>
              )}
            </div>
          ) : tab === "comparison" ? (
            <div className="proactive-comparison">
              {!template ? (
                <div className="empty small-empty">
                  <p>
                    Chọn mẫu chủ động để đối chiếu hợp đồng cũ với nguồn mới.
                  </p>
                </div>
              ) : !comparison ? (
                <div className="empty small-empty">
                  <p>Mẫu trống không có hợp đồng cũ để đối chiếu. Dữ liệu xuất lấy từ file thống kê doanh thu bạn tải lên.</p>
                </div>
              ) : (
                <>
                  <div className="mapping-note">
                    <Info size={18} />
                    <p>
                      Dữ liệu xuất lấy từ nguồn trong kỳ. Các hợp đồng dưới đây
                      giúp bạn kiểm tra chênh lệch với dữ liệu cũ có sẵn trong
                      mẫu.
                    </p>
                  </div>
                  <div className="table-scroll" tabIndex={0} role="region" aria-label="Bảng đối chiếu mẫu chủ động, cuộn ngang để xem đầy đủ">
                    <table>
                      <thead>
                        <tr>
                          <th>Trạng thái</th>
                          <th>Khách hàng / Hợp đồng</th>
                          <th className="right">Số tiền</th>
                        </tr>
                      </thead>
                      <tbody>
                        {[
                          [comparison.onlyInTemplate, "Chỉ có trong mẫu cũ"],
                          [comparison.onlyInSource, "Có mới trong nguồn"],
                          [comparison.changed, "Số tiền thay đổi so với mẫu"],
                        ].flatMap(([rows, label]) =>
                          rows.map((r, i) => (
                            <tr key={`${label}:${i}`}>
                              <td>{label}</td>
                              <td>
                                <span className="customer-name">
                                  {r.customer}
                                </span>
                                <code>{r.contract}</code>
                              </td>
                              <td className="right money">
                                {money(r.amount)} đ
                              </td>
                            </tr>
                          )),
                        )}
                        {!diffCount && (
                          <tr>
                            <td colSpan="3" className="no-results">
                              Danh sách và số tiền khớp dữ liệu trong mẫu.
                            </td>
                          </tr>
                        )}
                      </tbody>
                    </table>
                  </div>
                  <p className="mapping-footnote">
                    Đối chiếu toàn bộ nguồn hợp lệ trong kỳ, trước khi tích chọn để xuất. {" "}
                    Tổng mẫu: {formatMoney(template.info.total)} đ · Tổng nguồn
                    trong kỳ: {formatMoney(result.total)} đ · Chênh lệch:{" "}
                    {formatMoney(comparison.difference)} đ.
                  </p>
                </>
              )}
            </div>
          ) : (
            <div className="mapping">
              <div className="mapping-note">
                <Info size={18} />
                <p>
                  Ánh xạ theo tên tiêu đề thực tế. Không dùng cột Hoa hồng đại
                  lý, Chiết khấu Đại lý/mối quan hệ hay Doanh thu thực tế để
                  tính tiền chủ động.
                </p>
              </div>
              <div className="table-scroll" tabIndex={0} role="region" aria-label="Bảng ánh xạ dữ liệu chủ động, cuộn ngang để xem đầy đủ">
              <table>
                <thead>
                  <tr>
                    <th>Cột nguồn</th>
                    <th>Vị trí thực tế</th>
                    <th>Sử dụng</th>
                  </tr>
                </thead>
                <tbody>
                  {Object.entries(PROACTIVE_COLUMNS).map(([key, label]) => (
                    <tr key={key}>
                      <td>{label}</td>
                      <td>
                        <code>{source.mapping[key].col || "Không có"}</code>
                      </td>
                      <td>
                        {
                          {
                            source: "Lọc đúng nguồn Chủ động",
                            customer: "Tên khách hàng",
                            tax: "Mã số thuế (văn bản)",
                            contract: "Số hợp đồng (văn bản)",
                            package: "Gói dịch vụ",
                            actual: "Giá trị thực hợp đồng và cơ sở doanh thu",
                            integration: "Trừ khỏi doanh thu tính hoa hồng",
                            design: "Trừ khỏi doanh thu tính hoa hồng",
                            rate: "Hoa hồng khách hàng",
                            amount: "Chiết khấu và tổng tiền đề nghị",
                            paidAt: "Lọc kỳ, ngày thanh toán",
                            staff: "Thông tin tham chiếu",
                            paymentStatus:
                              "Thông tin tham chiếu, không thay thế ngày thanh toán",
                          }[key]
                        }
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
              </div>
            </div>
          )}
          </div>
        </section>
        <div className="proactive-bottom">
          <section id="proactive-payment" className="panel proactive-payment">
            <div className="aside-heading">
              <h3>Thông tin thanh toán chủ động</h3>
              <WalletCards size={18} />
            </div>
            <p className="proactive-caption">
              Người nhận thanh toán của biên bản chủ động. Lưu riêng để dùng lại
              ở kỳ sau.
            </p>
            <form
              onSubmit={(e) => {
                e.preventDefault();
                savePayment();
              }}
            >
              <div className="payment-inputs">
                {Object.entries(paymentLabels).map(([key, label]) => (
                  <label key={key}>
                    {label}
                    <input
                      aria-label={`${label} chủ động`}
                      type="text"
                      inputMode={key === "account" ? "numeric" : undefined}
                      autoComplete="off"
                      value={payment[key] || ""}
                      onChange={(e) => {
                        setPayment({ ...payment, [key]: e.target.value });
                        setDirty(true);
                      }}
                      placeholder={
                        key === "account" ? "Bảo toàn số 0 đầu" : label
                      }
                      disabled={!!busy}
                    />
                  </label>
                ))}
              </div>
              <div className="proactive-payment-actions">
                <span>
                  {dirty
                    ? "Có thay đổi chưa lưu cho kỳ sau; file xuất dùng thông tin đang nhập."
                    : Object.values(payment).some(Boolean)
                      ? "Thông tin đã lưu trên trình duyệt này."
                      : "Chưa có tài khoản chủ động đã lưu."}
                </span>
                <button
                  className="button secondary"
                  type="submit"
                  disabled={!!busy}
                >
                  <Save size={15} />
                  Lưu tài khoản chủ động
                </button>
              </div>
            </form>
            {template?.info.rawAccount && (
              <div className="template-account">
                <p>
                  <strong>Tài khoản có sẵn trong mẫu:</strong>
                </p>
                <p className="account-preview">{template.info.rawAccount}</p>
                <button
                  className="text-button"
                  disabled={!!busy}
                  onClick={() => {
                    setPayment({
                      ...emptyPayment,
                      ...template.info.templatePayment,
                    });
                    setDirty(true);
                  }}
                >
                  Dùng tài khoản từ mẫu
                </button>
              </div>
            )}
          </section>
          <section id="proactive-export" className="panel export-card">
            <div className="aside-heading">
              <h3>Xuất biên bản chủ động</h3>
              <FileCheck2 size={18} />
            </div>
            <DocumentInfoFields controller={documentInfo} kind="chủ động" disabled={!!busy} />
            <label>
              Ngày lập giấy đề nghị
              <input
                aria-label="Ngày lập đề nghị chủ động"
                type="date"
                value={requestDate}
                onChange={(e) => setRequestDate(e.target.value)}
                disabled={!!busy}
              />
            </label>
            <p>
              <FileSpreadsheet size={15} />
              Hai sheet từ bản sao mẫu gốc
            </p>
            <button
              className="button primary"
              disabled={!canExport}
              onClick={exportFile}
            >
              <ArrowDownToLine size={17} />
              Xuất file chủ động .xlsx
            </button>
            <span className="export-hint">
              {selectedResult
                ? selection.count ? `${selection.count} hợp đồng đã chọn · ${formatMoney(selectedResult.total)} đ` : "Tích chọn ít nhất một hợp đồng để xuất"
                : "Chọn dữ liệu và mẫu để xuất"}
            </span>
          </section>
        </div>
        <footer className="page-footer">
          <span>
            <ShieldCheck size={14} />
            Dữ liệu chủ động được xử lý trên thiết bị
          </span>
          <div>
            <button
              className="text-button"
              onClick={() =>
                download(
                  JSON.stringify(
                    { kind: "proactive-payment", version: 1, payment },
                    null,
                    2,
                  ),
                  "Tai_khoan_Chu_dong.json",
                  "application/json",
                )
              }
            >
              Sao lưu tài khoản chủ động
            </button>
            <span>·</span>
            <button
              className="text-button"
              disabled={!!busy}
              onClick={() => restoreRef.current.click()}
            >
              Khôi phục tài khoản chủ động
            </button>
            <input
              ref={restoreRef}
              type="file"
              accept=".json"
              aria-label="Khôi phục tài khoản chủ động"
              hidden
              onChange={(e) => restore(e.target.files[0])}
            />
          </div>
        </footer>
        <DeveloperCredit />
      </main>
        <ExportDock canExport={canExport} busy={!!busy} onExport={exportFile} total={selectedResult?.total}
          count={selection.count} hint={exportHint} label="Xuất Excel" />
      {busy && <ProcessingState message={busy} />}
    </div>
  );
}
