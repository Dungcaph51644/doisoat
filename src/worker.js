import { readSource } from "./lib/reconcile.js";
import { inspectTemplate, exportWorkbook } from "./lib/export.js";
import { readProactiveSource } from "./lib/proactive.js";
import {
  inspectProactiveTemplate,
  exportProactiveWorkbook,
} from "./lib/proactive-export.js";
self.onmessage = async ({ data }) => {
  const { id, task, args } = data;
  try {
    const value =
      task === "source"
        ? await readSource(args.bytes)
        : task === "template"
          ? await inspectTemplate(args.bytes)
          : task === "export"
            ? await exportWorkbook(
                args.template,
                args.result,
                args.payments,
                args.requestDate,
                args.documentInfo,
              )
            : task === "proactive-source"
              ? await readProactiveSource(args.bytes)
              : task === "proactive-template"
                ? await inspectProactiveTemplate(args.bytes)
                : task === "proactive-export"
                  ? await exportProactiveWorkbook(
                      args.template,
                      args.result,
                      args.payment,
                      args.requestDate,
                      args.documentInfo,
                    )
                  : null;
    self.postMessage(
      { id, value },
      value instanceof Uint8Array ? [value.buffer] : [],
    );
  } catch (e) {
    self.postMessage({ id, error: e.message || "Có lỗi khi xử lý Excel." });
  }
};
