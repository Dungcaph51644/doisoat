const DB = "doisoat-ctv-v1";
function open() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB, 1);
    req.onupgradeneeded = () => req.result.createObjectStore("settings");
    req.onsuccess = () => resolve(req.result);
    req.onerror = () =>
      reject(
        new Error(
          "Không mở được nơi lưu trên trình duyệt. Kiểm tra quyền lưu dữ liệu của trang.",
        ),
      );
  });
}
export async function readSetting(key) {
  const db = await open();
  return new Promise((resolve, reject) => {
    const tx = db.transaction("settings", "readonly");
    const req = tx.objectStore("settings").get(key);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(new Error("Không đọc được dữ liệu đã lưu."));
    tx.oncomplete = () => db.close();
  });
}
export async function saveSetting(key, value) {
  const db = await open();
  return new Promise((resolve, reject) => {
    const tx = db.transaction("settings", "readwrite");
    tx.oncomplete = () => {
      db.close();
      resolve();
    };
    tx.onerror = tx.onabort = () => {
      db.close();
      reject(
        new Error(
          "Không lưu được dữ liệu. Bộ nhớ trình duyệt có thể đã đầy hoặc bị chặn.",
        ),
      );
    };
    try { tx.objectStore("settings").put(value, key); }
    catch {
      db.close(); reject(new Error("Không lưu được dữ liệu. Bộ nhớ trình duyệt có thể đã đầy hoặc bị chặn."));
    }
  });
}
export async function deleteSetting(key) {
  const db = await open();
  return new Promise((resolve, reject) => {
    const tx = db.transaction("settings", "readwrite");
    tx.oncomplete = () => { db.close(); resolve(); };
    tx.onerror = tx.onabort = () => {
      db.close(); reject(new Error("Không xóa được bản nháp trên trình duyệt."));
    };
    try { tx.objectStore("settings").delete(key); }
    catch { db.close(); reject(new Error("Không xóa được bản nháp trên trình duyệt.")); }
  });
}
export function download(data, filename, type) {
  const url = URL.createObjectURL(new Blob([data], { type }));
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}
