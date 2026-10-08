import {createWorkbookFileFormats, workbookFileFormat, type WorkbookFileDiagnostic} from "./workbook-file-formats";
import type {WorkbookSession} from "@msheet/session";
import type {RuntimeMsheetAdapterOptions, RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";

export class WorkbookFileOpenError extends Error {
  constructor(readonly code: "workbook-changed" | "file-too-large", message: string) {super(message); this.name = "WorkbookFileOpenError";}
}

export function createWorkbookFileOpen(host: {readonly session: WorkbookSession; replaceDocument(document: RuntimeWorkbookDocument): WorkbookSession}, options: RuntimeMsheetAdapterOptions) {
  const formats = createWorkbookFileFormats(options);
  let request = 0, disposed = false;
  let diagnostics: readonly WorkbookFileDiagnostic[] = [];
  return {
    get diagnostics() {return diagnostics;},
    async open(file: Pick<File, "size" | "arrayBuffer"> & Partial<Pick<File, "name" | "type">>): Promise<WorkbookSession | null> {
      if (disposed) throw new Error("Workbook file host is disposed.");
      const id = ++request, session = host.session, before = session.snapshot();
      try {
        if (file.size > (options.maxFileBytes ?? 64 * 1024 * 1024)) throw new WorkbookFileOpenError("file-too-large", "Workbook file exceeds the byte limit.");
        const bytes = new Uint8Array(await file.arrayBuffer());
        if (bytes.byteLength > (options.maxFileBytes ?? 64 * 1024 * 1024)) throw new WorkbookFileOpenError("file-too-large", "Workbook file exceeds the byte limit.");
        const adapter = await formats(workbookFileFormat(file));
        const imported = await adapter.import(bytes);
        if (disposed || id !== request) return null;
        const current = host.session.snapshot();
        if (host.session !== session || current.workbook !== before.workbook || current.editing !== before.editing)
          throw new WorkbookFileOpenError("workbook-changed", "The workbook changed while the file was opening. Please open the file again.");
        const replacement = host.replaceDocument(imported.document);
        diagnostics = Object.freeze(imported.diagnostics.map((item: WorkbookFileDiagnostic) => Object.freeze({code: item.code, message: item.message, ...(item.sheetName === undefined ? {} : {sheetName: item.sheetName})})));
        return replacement;
      } catch (error) {if (disposed || id !== request) return null; throw error;}
    },
    cancelPending() {request++;},
    dispose() {disposed = true; request++;},
  };
}
