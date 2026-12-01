import { useId, useRef, useState } from "react";
import {
  ArrowDownToLine, ArrowUpFromLine, CalendarDays, Check, CheckCircle2,
  ChevronDown, FileCheck2, FileSpreadsheet, FolderOpen, LoaderCircle,
  RefreshCw, ShieldCheck,
} from "lucide-react";
import TemplateDownloadButton from "./TemplateDownloadButton.jsx";
import { formatMoney } from "./lib/vietnamese.js";

export function UploadCard({ title, description, value, onFile, busy, kind = "source", templateKind = "ctv" }) {
  const inputRef = useRef(null);
  const dragDepth = useRef(0);
  const [over, setOver] = useState(false);
  const isTemplate = kind === "template";
  function choose(file) {
    if (file && !busy) onFile(file);
    if (inputRef.current) inputRef.current.value = "";
  }
  function endDrag() {
    dragDepth.current = 0;
    setOver(false);
  }
  return (
    <div
      className={`upload-card ${value ? "loaded" : ""} ${over && !busy ? "dragover" : ""} ${busy ? "is-processing" : ""}`}
      aria-busy={!!busy}
      onDragEnter={(event) => {
        event.preventDefault();
        if (!busy && event.dataTransfer.types.includes("Files")) {
          dragDepth.current += 1;
          setOver(true);
        }
      }}
      onDragOver={(event) => {
        event.preventDefault();
        event.dataTransfer.dropEffect = busy ? "none" : "copy";
      }}
      onDragLeave={(event) => {
        event.preventDefault();
        dragDepth.current = Math.max(0, dragDepth.current - 1);
        if (dragDepth.current === 0) setOver(false);
      }}
      onDrop={(event) => {
        event.preventDefault();
        endDrag();
        choose(event.dataTransfer.files[0]);
      }}
      onDragEnd={endDrag}
    >
      <div className={`file-icon ${kind}`} aria-hidden="true">
        {busy ? <LoaderCircle size={23} className="spin" /> : <FileSpreadsheet size={23} />}
        {!busy && value && <CheckCircle2 className="upload-complete-mark" size={15} />}
      </div>
      <div className="upload-copy">
        <h3>{title}</h3>
        <p className={value ? "filename" : ""} title={value?.name}>{value?.name || description}</p>
        <span className={`subtle ${value ? "upload-success" : ""}`}>
          {busy ? "Đang xử lý tệp…" : value ? <><Check size={13} aria-hidden="true" />{isTemplate ? "Đã lưu mẫu trên trình duyệt" : `${value.count ?? 0} dòng dữ liệu đã đọc`}</> : "Kéo thả file .xlsx · Tối đa 25 MB"}
        </span>
      </div>
      <div className="upload-actions">
        {isTemplate && <TemplateDownloadButton template={value} disabled={!!busy} label={templateKind === "proactive" ? "Tải mẫu biên bản chủ động" : "Tải mẫu biên bản CTV"} kind={templateKind} />}
        <button type="button" className="button secondary small upload-choose" disabled={!!busy} onClick={() => inputRef.current?.click()}>
          {value ? <RefreshCw size={14} aria-hidden="true" /> : <ArrowUpFromLine size={15} aria-hidden="true" />}
          {value ? (isTemplate ? "Thay mẫu" : "Thay file") : "Chọn file"}
        </button>
      </div>
      <input ref={inputRef} aria-label={title} type="file" accept=".xlsx" hidden disabled={!!busy} onChange={(event) => choose(event.target.files[0])} />
      <div className="drop-indicator" aria-hidden="true"><ArrowDownToLine size={22} /><span>Thả tệp để tải lên</span></div>
    </div>
  );
}

export function Metric({ icon: Icon, title, value, unit, primary }) {
  return (
    <div className={`stat ${primary ? "stat-primary" : ""}`} data-monetary={unit === "đ"}>
      <div className="stat-top"><span>{title}</span><span className="stat-icon" aria-hidden="true">{Icon && <Icon size={18} />}</span></div>
      <div className="stat-value"><span key={String(value)} className="metric-number">{typeof value === "number" ? formatMoney(value) : value}</span>{unit && <span className="stat-unit">{unit}</span>}</div>
      <span className="stat-accent" aria-hidden="true" />
    </div>
  );
}

const workflowSteps = [
  { id: "files", title: "Tải tệp", description: "Dữ liệu & mẫu", icon: FolderOpen },
  { id: "period", title: "Chọn kỳ", description: "Ngày bắt đầu, kết thúc", icon: CalendarDays },
  { id: "review", title: "Kiểm tra", description: "Chọn hợp đồng", icon: FileCheck2 },
  { id: "export", title: "Xuất Excel", description: "Hoàn tất biên bản", icon: ArrowDownToLine },
];
export function Workflow({ source, template, result, canExport, busy, onStep }) {
  const completed = [!!(source && template), !!result, !!canExport, false];
  const current = completed.findIndex((done) => !done);
  return (
    <nav className="workflow" aria-label="Các bước đối soát"><ol>
      {workflowSteps.map(({ id, title, description, icon: Icon }, index) => {
        const done = completed[index] && index < current;
        const content = <><span className="workflow-marker" aria-hidden="true">{done ? <Check size={16} /> : <Icon size={17} />}</span><span className="workflow-copy"><strong>{title}</strong><small>{description}</small></span><span className="workflow-number" aria-hidden="true">0{index + 1}</span></>;
        return <li key={id} className={`workflow-step ${done ? "is-complete" : ""} ${index === current ? "is-current" : ""}`} aria-current={index === current ? "step" : undefined}>{onStep ? <button type="button" onClick={() => onStep(id, index)} disabled={!!busy}>{content}</button> : <div>{content}</div>}</li>;
      })}
    </ol></nav>
  );
}

export function ProcessingState({ message }) {
  if (!message) return null;
  return (
    <div className="processing-state" role="status" aria-live="polite">
      <div className="processing-card">
      <div className="processing-graphic" aria-hidden="true"><FileSpreadsheet size={30} /><span className="processing-scan" /><LoaderCircle className="spin" size={17} /></div>
      <div className="processing-content"><strong>{message}</strong><p>Đang xử lý an toàn trên thiết bị của bạn</p><div className="processing-skeleton" aria-hidden="true"><span /><span /><span /></div></div>
      </div>
    </div>
  );
}

export function GroupSummary({ group, index = 0 }) {
  const [expanded, setExpanded] = useState(false);
  const detailId = useId();
  const records = group.records || group.rows || group.contracts || [];
  const name = group.name || group.label || "Chưa có tên CTV";
  return (
    <div className={`group-summary ${expanded ? "is-expanded" : ""}`}>
      <button type="button" className="group-summary-toggle" aria-expanded={expanded} aria-controls={detailId} onClick={() => setExpanded((open) => !open)}>
        <span className={`mini-avatar tone-${index % 3}`} aria-hidden="true">{name.trim().split(" ").slice(-1)[0].slice(0, 1)}</span>
        <span className="group-summary-copy"><strong>{name}</strong><span>{records.length} hợp đồng{group.phone ? ` · ${group.phone}` : ""}</span><b>{formatMoney(group.total ?? 0)} <small>đ</small></b></span>
        <ChevronDown size={16} className="group-summary-chevron" aria-hidden="true" />
      </button>
      <div id={detailId} className="group-summary-detail" inert={!expanded ? true : undefined} aria-hidden={!expanded}>
        <div className="group-summary-detail-inner"><ul>{records.map((record, recordIndex) => <li key={`${record.sourceSheet || ""}:${record.sourceRow ?? recordIndex}`}><span><strong>{record.customer || record.contract || `Hợp đồng ${recordIndex + 1}`}</strong>{record.customer && record.contract && <small>{record.contract}</small>}</span><b>{formatMoney(record.amount ?? 0)} đ</b></li>)}</ul></div>
      </div>
    </div>
  );
}

export function ExportDock({ canExport, busy, onExport, total, count, hint, label = "Xuất Excel" }) {
  return (
    <div className="export-dock">
      <div className="export-dock-meta"><span className="export-dock-icon" aria-hidden="true"><ShieldCheck size={19} /></span><div><span>{count ? `${count} hợp đồng được chọn` : "Chưa chọn hợp đồng"}</span><strong>{total == null ? "—" : formatMoney(total)} <small>đ</small></strong>{hint && <small className="export-dock-hint">{hint}</small>}</div></div>
      <button type="button" className="button primary export-dock-button" disabled={!canExport || !!busy} onClick={onExport}>{busy ? <LoaderCircle size={17} className="spin" aria-hidden="true" /> : <ArrowDownToLine size={17} aria-hidden="true" />}{label}</button>
    </div>
  );
}
