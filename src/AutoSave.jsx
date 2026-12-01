import { useCallback, useEffect, useRef, useState } from "react";
import { CheckCircle2, Save, RefreshCw, AlertTriangle } from "lucide-react";
import { saveSetting, deleteSetting } from "./lib/storage.js";

export function useAutoSave(key, value, enabled) {
  const dirty = useRef(false), paused = useRef(false);
  const latest = useRef({ value: null, enabled: false, revision: 0 });
  if (latest.current.value !== value || latest.current.enabled !== enabled) {
    latest.current = { value, enabled, revision: latest.current.revision + 1 };
    if (!enabled || !value) { dirty.current = false; paused.current = false; }
    else if (!paused.current) dirty.current = true;
  }
  const queue = useRef(Promise.resolve()), timer = useRef();
  const [status, setStatus] = useState({ state: "idle", savedAt: "", error: "" });
  const flush = useCallback(() => {
    clearTimeout(timer.current);
    const current = latest.current;
    if (paused.current || !current.enabled || !current.value || !dirty.current) return queue.current;
    setStatus((old) => ({ ...old, state: "saving", error: "" }));
    const task = queue.current.catch(() => {}).then(async () => {
      const savedAt = new Date().toISOString();
      try {
        await saveSetting(key, { version: 1, savedAt, data: current.value });
        if (latest.current.revision === current.revision) {
          dirty.current = false;
          setStatus({ state: "saved", savedAt, error: "" });
        }
      } catch (error) {
        if (latest.current.revision === current.revision)
          setStatus((old) => ({ ...old, state: "error", error: error.message }));
        throw error;
      }
    });
    queue.current = task;
    return task;
  }, [key]);
  useEffect(() => {
    if (paused.current || !enabled || !value) return;
    dirty.current = true;
    setStatus((old) => ({ ...old, state: "pending", error: "" }));
    timer.current = setTimeout(() => { flush().catch(() => {}); }, 300);
    return () => clearTimeout(timer.current);
  }, [value, enabled, flush]);
  useEffect(() => {
    const leave = (event) => {
      if (paused.current || !dirty.current || !latest.current.enabled) return;
      flush().catch(() => {});
      event.preventDefault(); event.returnValue = "";
    };
    const hide = () => {
      if (document.visibilityState === "hidden") flush().catch(() => {});
    };
    window.addEventListener("beforeunload", leave);
    document.addEventListener("visibilitychange", hide);
    return () => {
      window.removeEventListener("beforeunload", leave);
      document.removeEventListener("visibilitychange", hide);
    };
  }, [flush]);
  const clear = useCallback(async () => {
    clearTimeout(timer.current);
    const previous = latest.current;
    paused.current = true;
    latest.current = { value: null, enabled: false, revision: latest.current.revision + 1 };
    dirty.current = false;
    const task = queue.current.catch(() => {}).then(() => deleteSetting(key));
    queue.current = task;
    try {
      await task;
      setStatus({ state: "idle", savedAt: "", error: "" });
    } catch (error) {
      paused.current = false;
      latest.current = { ...previous, revision: latest.current.revision + 1 };
      dirty.current = !!previous.enabled;
      setStatus((old) => ({ ...old, state: "error", error: error.message }));
      throw error;
    }
  }, [key]);
  const state = enabled && dirty.current && status.state === "saved" ? "pending" : status.state;
  return { ...status, state, flush, clear };
}

export default function DraftStatus({ draft, profile, workspace, restored, kind, busy, onNew }) {
  const states = [draft, profile, workspace].filter(Boolean);
  const error = states.find((s) => s.state === "error")?.error;
  const pending = states.some((s) => s.state === "pending" || s.state === "saving");
  const savedAt = draft.savedAt && new Date(draft.savedAt).toLocaleTimeString("vi-VN");
  return (
    <section className="draft-status" aria-label={`Bản nháp ${kind}`}>
      <div role="status">
        {error ? <AlertTriangle size={17} /> : pending ? <Save size={17} /> : <CheckCircle2 size={17} />}
        <div>
          <strong>{error ? "Chưa lưu được bản nháp" : pending ? "Đang lưu bản nháp…" : savedAt ? `Đã lưu bản nháp lúc ${savedAt}` : "Bản nháp tự lưu trên máy này"}</strong>
          <span>{error || (restored ? "Đã khôi phục phiên đối soát trước. " : "") + "File nguồn, mẫu, kỳ và các ô tích được lưu riêng cho mục này."}</span>
        </div>
      </div>
      <div className="draft-actions">
        <button type="button" className="text-button" disabled={busy} onClick={() => {
          Promise.all(states.map((s) => s.flush())).catch(() => {});
        }}><Save size={14} />Lưu bản nháp ngay</button>
        <button type="button" className="text-button" disabled={busy} onClick={onNew}><RefreshCw size={14} />Bắt đầu phiên mới</button>
      </div>
    </section>
  );
}
