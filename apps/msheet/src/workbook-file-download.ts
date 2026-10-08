import {createWorkbookFileFormats, type WorkbookFileFormat} from "./workbook-file-formats";
import type {WorkbookSession} from "@msheet/session";
import type {RuntimeMsheetAdapterOptions} from "@msheet/msheet-format/runtime";

/** Capture the committed version before awaiting serialization or browser effects. */
export function createWorkbookFileDownload(session: WorkbookSession, options: RuntimeMsheetAdapterOptions,
  download: (bytes: Uint8Array, fileName: string, mimeType: string) => void = downloadBytes, workbookName = "Workbook") {
  const formats = createWorkbookFileFormats(options);
  return async (format: WorkbookFileFormat = "msheet") => {
    const document = session.snapshot().workbook.document();
    const adapter = await formats(format);
    const {bytes, diagnostics} = await adapter.export(document);
    download(bytes, `${workbookName}${adapter.format.extension}`, adapter.format.mimeType);
    return diagnostics;
  };
}

export function downloadBytes(bytes: Uint8Array, fileName: string, mimeType: string): void {
  const url = URL.createObjectURL(new Blob([bytes.slice().buffer], {type: mimeType}));
  const link = document.createElement("a");
  try {
    link.href = url; link.download = fileName; link.hidden = true;
    document.body.appendChild(link); link.click();
  } finally {
    link.remove();
    // Give the browser time to consume the download before releasing its URL.
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  }
}
