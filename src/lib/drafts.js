export const draftScope = (period) => JSON.stringify([period.start, period.end]);

// Persist original bytes and choices, then parse/recalculate with the current
// application on restoration. Never trust a cached total from a draft.
export function readReconciliationDraft(record, kind) {
  if (!record) return null;
  const data = record.data;
  const fileOK = (file) => file && typeof file.name === "string" &&
    (file.bytes instanceof ArrayBuffer || file.bytes instanceof Uint8Array) &&
    file.bytes.byteLength > 0 && file.bytes.byteLength <= 25 * 1024 * 1024;
  if (record.version !== 1 || data?.kind !== kind || !fileOK(data.sourceFile) ||
      (data.template !== null && !fileOK(data.template)) ||
      typeof data.period?.start !== "string" || typeof data.period?.end !== "string" ||
      typeof data.requestDate !== "string")
    throw new Error("Bản nháp không hợp lệ hoặc khác phiên bản. Bạn có thể tải lại file nguồn để bắt đầu phiên mới.");
  const choices = Object.fromEntries(Object.entries(data.choices || {})
    .filter(([key, ids]) => key.length < 100 && Array.isArray(ids))
    .map(([key, ids]) => [key, ids.filter((id) => typeof id === "string" && id.length < 300)]));
  return { ...data, choices, savedAt: record.savedAt, view: data.view || {} };
}
