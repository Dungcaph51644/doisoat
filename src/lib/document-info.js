export const DEFAULT_REQUEST_RECIPIENT = "Kính gửi: Giám đốc Công ty Cổ phần đầu tư CN&TM Softdreams";

export const DOCUMENT_INFO_LABELS = {
  staffName: "Nhân viên kinh doanh",
  department: "Bộ phận",
  accountantName: "Kế toán phụ trách",
  salesManagerName: "Trưởng phòng kinh doanh",
  directorName: "Giám đốc",
  chiefAccountantName: "Kế toán trưởng",
  paymentAccountantName: "Kế toán thanh toán",
};
export const DEFAULT_DOCUMENT_INFO = {
  staffName: "",
  department: "Phòng kinh doanh",
  accountantName: "",
  salesManagerName: "Nguyễn Hải Yến",
  directorName: "Vũ Chính Thuý",
  chiefAccountantName: "Nguyễn Hồng Nhung",
  paymentAccountantName: "Nguyễn Mai Liên",
};

export function cleanDocumentInfo(value) {
  return Object.fromEntries(Object.keys(DEFAULT_DOCUMENT_INFO).map((key) => [
    key, typeof value?.[key] === "string" ? value[key].trim() : DEFAULT_DOCUMENT_INFO[key],
  ]));
}

export function hasDocumentInfo(value) {
  const info = cleanDocumentInfo(value);
  return Object.values(info).every((text) => !!text && text.length <= 100);
}

export function validateDocumentInfo(value) {
  const info = cleanDocumentInfo(value);
  if (!info.staffName) throw new Error("Nhập tên nhân viên kinh doanh trước khi xuất biên bản.");
  if (!info.department) throw new Error("Nhập bộ phận trước khi xuất biên bản.");
  for (const [key, label] of Object.entries(DOCUMENT_INFO_LABELS)) {
    if (!info[key]) throw new Error(`Nhập ${label.toLocaleLowerCase("vi")} trước khi xuất biên bản.`);
    if (info[key].length > 100) throw new Error(`${label} tối đa 100 ký tự.`);
  }
  return info;
}
