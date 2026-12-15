import {createWorkbookFileFormats, workbookFileFormat, type WorkbookFileDiagnostic} from "./workbook-file-formats";
import type {WorkbookSession} from "@msheet/session";
import type {RuntimeMsheetAdapterOptions, RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";

export class WorkbookOpenCancelledError extends Error {
  constructor() {super("Workbook opening was cancelled."); this.name = "WorkbookOpenCancelledError";}
}

export class WorkbookFileOpenError extends Error {
  constructor(readonly code: "workbook-changed" | "file-too-large", message: string) {super(message); this.name = "WorkbookFileOpenError";}
}

export async function readWorkbookFileBytes(file: Pick<File, "size" | "arrayBuffer">, options: RuntimeMsheetAdapterOptions) {
  const limit = options.maxFileBytes ?? 64 * 1024 * 1024;
  if (file.size > limit) throw new WorkbookFileOpenError("file-too-large", "Workbook file exceeds the byte limit.");
  const bytes = new Uint8Array(await file.arrayBuffer());
  if (bytes.byteLength > limit) throw new WorkbookFileOpenError("file-too-large", "Workbook file exceeds the byte limit.");
  return bytes;
}

export async function readWorkbookFile(file: Pick<File, "size" | "arrayBuffer"> & Partial<Pick<File, "name" | "type">>, options: RuntimeMsheetAdapterOptions) {
  const bytes = await readWorkbookFileBytes(file, options);
  const adapter = await createWorkbookFileFormats(options)(workbookFileFormat(file));
  return adapter.import(bytes);
}

export function createWorkbookFileOpen(host: {readonly session: WorkbookSession; replaceDocument(document: RuntimeWorkbookDocument): WorkbookSession}, options: RuntimeMsheetAdapterOptions) {
  let request = 0, disposed = false;
  let diagnostics: readonly WorkbookFileDiagnostic[] = [];
  return {
    get diagnostics() {return diagnostics;},
    async open(file: Pick<File, "size" | "arrayBuffer"> & Partial<Pick<File, "name" | "type">>): Promise<WorkbookSession | null> {
      if (disposed) throw new Error("Workbook file host is disposed.");
      const id = ++request, session = host.session, before = session.snapshot();
      try {
        const imported = await readWorkbookFile(file, options);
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
