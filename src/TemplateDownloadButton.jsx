import { Download } from "lucide-react";
import { download } from "./lib/storage.js";

const blankTemplates = {
  ctv: "Mau_bien_ban_doi_soat_CTV.xlsx",
  proactive: "Mau_bien_ban_doi_soat_Chu_dong.xlsx",
};

export default function TemplateDownloadButton({ template, disabled, label, kind }) {
  const available = !!template?.bytes;
  const filename = blankTemplates[kind];
  return (
    <>
      <a
        className="button secondary small"
        aria-label={label}
        title="Tải mẫu trống có sẵn, không cần chọn mẫu trước"
        href={`${import.meta.env.BASE_URL}templates/${filename}`}
        download={filename}
      >
        <Download size={14} />
        Tải mẫu trống
      </a>
      {available && (
        <button
          type="button"
          className="button secondary small"
          aria-label={`${label} đã chọn`}
          title={`Tải lại mẫu đã chọn: ${template.name}`}
          disabled={disabled}
          onClick={() => download(
            template.bytes,
            template.name || "Mau_bien_ban_doi_soat.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          )}
        >
          <Download size={14} />
          Mẫu đã chọn
        </button>
      )}
    </>
  );
}
