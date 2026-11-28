let worker,
  serial = 0;
const pending = new Map();
export function runExcel(task, args) {
  if (!worker) {
    worker = new Worker(new URL("../worker.js", import.meta.url), {
      type: "module",
    });
    worker.onmessage = ({ data }) => {
      const p = pending.get(data.id);
      if (!p) return;
      clearTimeout(p.timer);
      pending.delete(data.id);
      data.error ? p.reject(new Error(data.error)) : p.resolve(data.value);
    };
    worker.onerror = () => {
      for (const p of pending.values()) {
        clearTimeout(p.timer);
        p.reject(
          new Error(
            "Tiến trình Excel đã dừng. Vui lòng tải lại trang và thử lại.",
          ),
        );
      }
      pending.clear();
      worker.terminate();
      worker = null;
    };
  }
  return new Promise((resolve, reject) => {
    const id = ++serial;
    const timer = setTimeout(() => {
      for (const p of pending.values()) {
        clearTimeout(p.timer);
        p.reject(
          new Error(
            "Xử lý quá 2 phút. Vui lòng giảm dung lượng file và thử lại.",
          ),
        );
      }
      pending.clear();
      worker?.terminate();
      worker = null;
    }, 120000);
    pending.set(id, { resolve, reject, timer });
    worker.postMessage({ id, task, args });
  });
}
