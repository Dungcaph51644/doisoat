import { useEffect, useRef, useState } from "react";
import { Save } from "lucide-react";
import { readSetting, saveSetting } from "./lib/storage.js";
import { useAutoSave } from "./AutoSave.jsx";
import { DEFAULT_DOCUMENT_INFO, DOCUMENT_INFO_LABELS, cleanDocumentInfo, hasDocumentInfo, validateDocumentInfo } from "./lib/document-info.js";

export function useDocumentInfo() {
  const [value, setValue] = useState(DEFAULT_DOCUMENT_INFO);
  const [ready, setReady] = useState(false), [saving, setSaving] = useState(false);
  const [status, setStatus] = useState(""), [error, setError] = useState("");
  const [draftLoaded, setDraftLoaded] = useState(false);
  const revision = useRef(0);
  useEffect(() => {
    let alive = true;
    Promise.all([readSetting("document-info"), readSetting("document-info-draft")]).then(([saved, draft]) => {
      const current = draft?.version === 1 ? draft.data : saved;
      if (alive && current) setValue(cleanDocumentInfo({ ...DEFAULT_DOCUMENT_INFO, ...current }));
      if (alive) setDraftLoaded(true);
    }).catch((e) => { if (alive) setError(e.message); })
      .finally(() => { if (alive) setReady(true); });
    return () => { alive = false; };
  }, []);
  function change(key, text) {
    setDraftLoaded(true);
    revision.current++;
    setValue((current) => ({ ...current, [key]: text }));
    setStatus(""); setError("");
  }
  async function persist() {
    const info = validateDocumentInfo(value), currentRevision = revision.current;
    setSaving(true); setStatus(""); setError("");
    try {
      await saveSetting("document-info", info);
      if (revision.current === currentRevision) {
        setValue(info); setStatus("Đã lưu trên trình duyệt.");
      }
      return info;
    } catch (e) {
      setError(e.message); throw e;
    } finally { setSaving(false); }
  }
  const draft = useAutoSave("document-info-draft", value, ready && draftLoaded);
  return { value, change, persist, ready, saving, status, error, draft, complete: hasDocumentInfo(value) };
}

export default function DocumentInfoFields({ controller, kind, disabled }) {
  const { value, change, persist, ready, saving, status, error, complete } = controller;
  return (
    <fieldset className="document-info" disabled={disabled || !ready || saving}>
      <legend>Người lập và người ký</legend>
      <label>
        Nhân viên kinh doanh <span aria-hidden="true">*</span>
        <input aria-label={`Nhân viên kinh doanh ${kind}`} required maxLength={100}
          autoComplete="name" placeholder="Nhập họ và tên" value={value.staffName}
          onChange={(event) => change("staffName", event.target.value)} />
      </label>
      <label>
        Kế toán phụ trách <span aria-hidden="true">*</span>
        <input aria-label={`Kế toán phụ trách ${kind}`} required maxLength={100}
          placeholder="Nhập kế toán phụ trách kỳ này" value={value.accountantName}
          onChange={(event) => change("accountantName", event.target.value)} />
      </label>
      <details className="document-signers">
        <summary>Người ký mặc định</summary>
        {["salesManagerName", "directorName", "chiefAccountantName", "paymentAccountantName"].map((key) => (
          <label key={key}>
            {DOCUMENT_INFO_LABELS[key]}
            <input aria-label={`${DOCUMENT_INFO_LABELS[key]} ${kind}`} required maxLength={100}
              value={value[key]} onChange={(event) => change(key, event.target.value)} />
          </label>
        ))}
      </details>
      <label>
        Bộ phận <span aria-hidden="true">*</span>
        <input aria-label={`Bộ phận ${kind}`} required maxLength={100}
          value={value.department} onChange={(event) => change("department", event.target.value)} />
      </label>
      <button type="button" className="button secondary small" disabled={!complete}
        onClick={() => persist().catch(() => {})}>
        <Save size={14} />{saving ? "Đang lưu…" : "Lưu người lập và người ký"}
      </button>
      <span className="document-info-hint">Dùng chung cho CTV và chủ động. Tự lưu khi xuất.</span>
      {!complete && <span className="document-info-message">Nhập đủ nhân viên kinh doanh, kế toán phụ trách và thông tin người ký để xuất.</span>}
      <span className={`document-info-message${error ? " error" : ""}`} role="status">{error || status}</span>
    </fieldset>
  );
}
