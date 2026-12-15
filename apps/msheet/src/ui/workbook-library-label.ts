import type {WorkbookLibraryEntry} from "../browser-persistence/workbook-library";

/** A workbook file name without its .msheet or .xlsx extension. */
export const workbookFileStem = (fileName: string) => fileName.replace(/\.(msheet|xlsx)$/i, "");
/** The name the workbook library shows for an entry: its name, else its file name without the extension. */
export const workbookLibraryLabel = (entry: Pick<WorkbookLibraryEntry, "name" | "fileName">, untitled: string) =>
  entry.name ?? (entry.fileName === null ? untitled : workbookFileStem(entry.fileName));
